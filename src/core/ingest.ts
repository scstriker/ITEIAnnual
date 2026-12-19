import ExcelJS from 'exceljs';
import {
  ITEI_CATEGORIES,
  ITEI_CATEGORY_MAP,
  type IngestionAnomaly,
  type IngestionBundle,
  type ITEICategoryId,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type MonthInferenceSource,
  type RawWorkItem,
  type SheetIpRow,
  type SheetProjectRow,
  type YearInferenceSource,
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
  '初稿',
  '终稿',
  '考评表',
  '月报',
  '模板',
]);

const LINE_NUMBER_PREFIX_RE =
  /^\s*(?:[（(]\s*\d{1,2}\s*[)）]|[①②③④⑤⑥⑦⑧⑨⑩]|\d{1,2}\s*[.、)）](?!\d))\s*/;

const ACTION_VERB_RE =
  /(完成|开展|推进|编写|撰写|整理|参与|参加|协助|修改|开发|完善|梳理|跟进|准备|合并|讨论|调研|设计|测试|部署|修订|核实|补充|汇总|维护|优化|更新|实现|验收|交付|申报|评审|归档|巡检|培训|答辩|汇报|启动|组织|形成|协调|分析|处理|处置|申请|构建|搭建|支撑)/;

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

function roundDays(n: number): number {
  return Math.round(n * 100) / 100;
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

/**
 * Parse reporting period string such as:
 * - "2025年12月26日-2026年1月25日" -> { year: 2026, month: 1 }
 * - "2026年6月26日-2026年7月25日" -> { year: 2026, month: 7 }
 * - "2026年6月26日-7月25日" -> { year: 2026, month: 7 }
 * - "2026年7月" -> { year: 2026, month: 7 }
 */
function parsePeriodFromText(raw: string): ParsedPeriod {
  const normalized = raw.replace(/\u3000/g, ' ').trim();
  if (!normalized) {
    return { year: null, month: null, matchedPeriodText: '' };
  }

  // 1. Full date range with start year and end year
  const fullRangeRe =
    /(20\d{2})\s*[年./-]\s*(1[0-2]|0?[1-9])\s*(?:月\s*\d{1,2}\s*日?)?\s*[-~—–至到]+\s*(20\d{2})\s*[年./-]\s*(1[0-2]|0?[1-9])\s*(?:月(?:\s*\d{1,2}\s*日?)?)?/;
  const mFull = normalized.match(fullRangeRe);
  if (mFull) {
    return {
      year: Number(mFull[3]),
      month: Number(mFull[4]),
      matchedPeriodText: mFull[0].trim(),
    };
  }

  // 2. Date range with single leading year: "2026年6月26日-7月25日"
  const shortRangeRe =
    /(20\d{2})\s*年\s*(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日?)?\s*[-~—–至到]+\s*(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日?)?/;
  const mShort = normalized.match(shortRangeRe);
  if (mShort) {
    return {
      year: Number(mShort[1]),
      month: Number(mShort[3]),
      matchedPeriodText: mShort[0].trim(),
    };
  }

  // 3. Single year & month: "2026年7月"
  const singleYmRe = /(20\d{2})\s*年\s*(1[0-2]|0?[1-9])\s*月(?:\s*\d{1,2}\s*日)?/;
  const mSingle = normalized.match(singleYmRe);
  if (mSingle) {
    return {
      year: Number(mSingle[1]),
      month: Number(mSingle[2]),
      matchedPeriodText: mSingle[0].trim(),
    };
  }

  // 3b. Numeric year & month: "2026-07" / "2026.7" / "2026/07"
  const numericYmRe = /(20\d{2})\s*[./-]\s*(1[0-2]|0?[1-9])(?=\D|$)/;
  const mNumeric = normalized.match(numericYmRe);
  if (mNumeric) {
    return {
      year: Number(mNumeric[1]),
      month: Number(mNumeric[2]),
      matchedPeriodText: mNumeric[0].trim(),
    };
  }

  // 4. Standalone year only (e.g. stale "2025年" header)
  const yearOnlyRe = /(20\d{2})\s*年/;
  const mYear = normalized.match(yearOnlyRe);
  if (mYear) {
    return {
      year: Number(mYear[1]),
      month: null,
      matchedPeriodText: mYear[0].trim(),
    };
  }

  return { year: null, month: null, matchedPeriodText: '' };
}

function parseMonthYearFromFilename(filename: string): { year: number | null; month: number | null } {
  const base = filename.split(/[\\/]/).pop() ?? filename;
  const stem = base.replace(/\.xlsx?$/i, '');

  const yearMatch = stem.match(/(20\d{2})/);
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
  const ymDash = stem.match(/20\d{2}[-_.](1[0-2]|0[1-9])(?=\D|$)/);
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
  if (/(?:部门|中心|考评|工作|总结|情况|知识|产权|月报|模板|修订|项目|副本)/.test(employeeName)) {
    return null;
  }
  if (!/^[\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z·]{1,19}$/.test(employeeName)) {
    return null;
  }

  return { employeeName, month, year };
}

/**
 * Format a normalized display name (`姓名-X月`, without `.xlsx` suffix).
 */
export function formatNormalizedReportDisplayName(
  employeeName: string | null | undefined,
  month: number
): string {
  const cleaned = normalizeEmployeeName(employeeName);
  const resolvedName = isPlaceholderEmployeeName(cleaned) ? '未填姓名' : cleaned;
  return `${resolvedName}-${month}月`;
}

function isPlausibleChineseName(candidate: string): boolean {
  const cleaned = candidate.replace(/[\u3000\s]+/g, '').trim();
  if (!cleaned) return false;
  if (NON_NAME_TOKENS.has(cleaned)) return false;
  if (GENERIC_SHEET_NAMES.has(cleaned.toLowerCase())) return false;
  if (/(?:部门|中心|考评|工作|总结|情况|知识|产权|月报|模板|修订|项目)/.test(cleaned)) {
    return false;
  }
  return /^[\u4e00-\u9fa5]{2,4}$/.test(cleaned);
}

function extractNameFromCellText(raw: string): string | null {
  const normalized = raw.replace(/\u3000/g, ' ').trim();
  if (!normalized) return null;
  const m = normalized.match(/姓\s*名\s*[：:]\s*([^\n\r]+)/);
  if (m) {
    const candidate = m[1].replace(/[\u3000\s]+/g, '').trim();
    return candidate.length > 0 ? candidate : null;
  }
  return null;
}

function extractNameFallback(workbook: ExcelJS.Workbook, filename: string): string {
  // 1. Sheet 1 tab name (if not generic like "Sheet1" or "模板")
  const sheet1Name = (workbook.worksheets[0]?.name ?? '').trim();
  if (sheet1Name && !GENERIC_SHEET_NAMES.has(sheet1Name.toLowerCase())) {
    const cleanedTab = sheet1Name.split(/[-_]/)[0].trim();
    if (isPlausibleChineseName(cleanedTab)) {
      return cleanedTab;
    }
    if (!/^sheet\s*\d*$/i.test(sheet1Name) && cleanedTab.length >= 2 && cleanedTab.length <= 8) {
      return cleanedTab;
    }
  }

  // 1b. Strict batch filename pattern (e.g. "2026年陈实-7月.xlsx", "2026-陈实-7月.xlsx", "陈实-07.xlsx")
  const strictBatch = parseStrictBatchFilename(filename);
  if (strictBatch?.employeeName) {
    return strictBatch.employeeName;
  }

  // 2. Filename pattern e.g. "传感与仪器中心-陈实-1月.xlsx", "2026_陈实_07.xlsx", or "2026年陈实7月考评表.xlsx"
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

  // 3. Secondary sheets A1 or tab name prefix (e.g. "陈实-项目情况表")
  for (const ws of workbook.worksheets.slice(1)) {
    const fromA1 = extractNameFromCellText(getCellText(ws.getCell('A1')));
    if (fromA1) return fromA1;
    const prefix = ws.name.split(/[-_]/)[0]?.trim() ?? '';
    if (isPlausibleChineseName(prefix)) return prefix;
  }

  return '未知姓名';
}

/**
 * Strip the built-in template category title header at the top of B3:B10 / B13:B20
 * (e.g. "1.\t纵向项目执行\n", "6.实验室和平台运维\n", "8.\t其他\n").
 */
function stripCategoryHeader(rawCellText: string, categoryId: ITEICategoryId): string {
  if (!rawCellText) return '';
  const catDef = ITEI_CATEGORY_MAP[categoryId];
  const specificHeaderRe = new RegExp(
    `^\\s*(?:[（(]?\\s*${categoryId}\\s*[)）]?\\s*[.、:：\\t ]*)?${escapeRegExp(catDef.name)}[：:\\t ]*(?:\\n|$)`
  );
  if (specificHeaderRe.test(rawCellText)) {
    return rawCellText.replace(specificHeaderRe, '');
  }
  for (const cat of ITEI_CATEGORIES) {
    const anyHeaderRe = new RegExp(
      `^\\s*(?:[（(]?\\s*[1-8]\\s*[)）]?\\s*[.、:：\\t ]*)${escapeRegExp(cat.name)}[：:\\t ]*(?:\\n|$)`
    );
    if (anyHeaderRe.test(rawCellText)) {
      return rawCellText.replace(anyHeaderRe, '');
    }
  }
  return rawCellText;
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

/**
 * Split cell B body text into raw item segments:
 * - Splits cleanly on numbered items (1)/(2), （1）/（2）, 1./2. at line starts (or inline after ；/。)
 * - Preserves multi-line single numbered items (e.g. M02 B5 7-line single "(1)" block)
 * - Splits unnumbered lines when each line is a distinct item while keeping open colon lists together
 */
function splitCellIntoRawSegments(bodyText: string): string[] {
  const trimmed = bodyText.replace(/\u3000/g, ' ').trim();
  if (!trimmed) return [];

  const normalized = trimmed
    .replace(/([;；。])\s*(?=(?:[（(]\s*\d{1,2}\s*[)）]|[①②③④⑤⑥⑦⑧⑨⑩]))/g, '$1\n')
    .replace(
      /(-\s*\d+(?:\.\d+)?\s*(?:天|工作日)?)\s+(?=(?:[（(]\s*\d{1,2}\s*[)）]|[①②③④⑤⑥⑦⑧⑨⑩]))/g,
      '$1\n'
    );

  const nonEmptyLines = normalized
    .split('\n')
    .map((l) => l.trim())
    .filter((l) => l.length > 0);

  if (nonEmptyLines.length === 0) return [];

  const hasNumberedLine = nonEmptyLines.some((l) => LINE_NUMBER_PREFIX_RE.test(l));

  if (hasNumberedLine) {
    const segments: string[] = [];
    for (const line of nonEmptyLines) {
      if (LINE_NUMBER_PREFIX_RE.test(line) || segments.length === 0) {
        segments.push(line);
      } else {
        segments[segments.length - 1] = `${segments[segments.length - 1]}\n${line}`;
      }
    }
    return segments;
  }

  if (nonEmptyLines.length === 1) {
    const single = nonEmptyLines[0];
    const semiParts = single
      .split(/[；;]/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (
      semiParts.length > 1 &&
      semiParts.every((p) => /^[【\[]/.test(p) || hasTrailingWorkdayMarker(p))
    ) {
      return semiParts;
    }
    return [single];
  }

  const segments: string[] = [];
  let inOpenColonBlock = false;

  for (const line of nonEmptyLines) {
    const startsExplicitItem = /^(?:[【\[]|[-•·*]\s+)/.test(line);
    if (segments.length === 0 || startsExplicitItem || !inOpenColonBlock) {
      segments.push(line);
      inOpenColonBlock = /[：:]$/.test(line) && !hasTrailingWorkdayMarker(line);
    } else {
      segments[segments.length - 1] = `${segments[segments.length - 1]}\n${line}`;
      if (hasTrailingWorkdayMarker(line) || /[。；;]$/.test(line)) {
        inOpenColonBlock = false;
      }
    }
  }

  return segments;
}

/**
 * Strip leading item numbering and extract trailing workdays (- 3, -3.5, —2, - 2天, （3天）).
 */
function parseWorkdaysAndCleanText(rawSegment: string): {
  cleanedText: string;
  itemizedDays: number | null;
} {
  let work = rawSegment.replace(LINE_NUMBER_PREFIX_RE, '').trim();
  let itemizedDays: number | null = null;

  // 1. Check trailing parenthesized days: "（3天）", "(2.5天)"
  const parenMatch = work.match(
    /\s*[（(]\s*(\d+(?:\.\d+)?)\s*(?:天|工作日|日|d|days?)\s*[)）]\s*[;；,\s]*$/i
  );
  if (parenMatch && parenMatch.index !== undefined) {
    const val = Number(parenMatch[1]);
    if (Number.isFinite(val) && val >= 0 && val <= 31) {
      itemizedDays = val;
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
      const charBeforeDash = absDashIndex > 0 ? work[absDashIndex - 1] : '';
      const hasUnit = Boolean(dashMatch[3]);
      if (!/\d/.test(charBeforeDash) || hasUnit) {
        const val = Number(dashMatch[2]);
        if (Number.isFinite(val) && val >= 0 && val <= 31) {
          itemizedDays = val;
          work = work.slice(0, dashMatch.index);
        }
      }
    }
  }

  const cleanedText = work.replace(/[;；\s]+$/g, '').trim();
  return { cleanedText, itemizedDays };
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

/**
 * Detect truncated fragment items such as M07 B7 "(1) 原子级".
 */
function detectTruncatedFragment(
  cleanedText: string,
  itemizedDays: number | null,
  categoryCellDays: number
): boolean {
  const compact = cleanedText.replace(/\s+/g, '');
  if (compact.length === 0 || compact.length > 6) return false;
  if (/[。；;！!.]/.test(compact)) return false;
  if (ACTION_VERB_RE.test(compact)) return false;
  return categoryCellDays === 0 || itemizedDays === null;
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
      id: `M${pad2(month)}-STALE_SHEET2_DATE-Sheet2!B1`,
      type: 'STALE_SHEET2_DATE',
      severity: 'info',
      month,
      cellRef: 'Sheet2!B1',
      message: `${month}月附表“${sheet2.name}”首行残留上年度日期（${s2Period.matchedPeriodText}）`,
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
          id: `M${pad2(month)}-BROKEN_SHEET2_BANNER-Sheet2!A${r}`,
          type: 'BROKEN_SHEET2_BANNER',
          severity: 'warning',
          month,
          cellRef: `Sheet2!A${r}`,
          message: `${month}月附表“${sheet2.name}”第${r}行“${colA || colBCompact}”横幅错位覆盖表头，已按动态锚点容错解析`,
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
    throw new Error(`Workbook "${input.filename}" contains no worksheets.`);
  }

  const anomalies: IngestionAnomaly[] = [];

  // 1. Detect month (slot > sheet_period > filename > fallback) and yearHint independently (sheet_period > filename > fallback)
  const a1Raw =
    getCellText(sheet1.getCell('A1')) ||
    getCellText(sheet1.getCell('B1')) ||
    getCellText(sheet1.getCell('C1'));
  const periodParsed = parsePeriodFromText(a1Raw);
  const fnParsed = parseMonthYearFromFilename(input.filename);

  const hasValidTargetMonth =
    typeof input.targetMonth === 'number' &&
    Number.isInteger(input.targetMonth) &&
    input.targetMonth >= 1 &&
    input.targetMonth <= 12;

  let month: number;
  let monthSource: MonthInferenceSource;
  if (hasValidTargetMonth) {
    month = input.targetMonth!;
    monthSource = 'slot';
  } else if (periodParsed.month !== null) {
    month = periodParsed.month;
    monthSource = 'sheet_period';
  } else if (fnParsed.month !== null) {
    month = fnParsed.month;
    monthSource = 'filename';
  } else {
    month = 1;
    monthSource = 'fallback';
  }

  let yearHint: number;
  let yearSource: YearInferenceSource;
  if (periodParsed.year !== null) {
    yearHint = periodParsed.year;
    yearSource = 'sheet_period';
  } else if (fnParsed.year !== null) {
    yearHint = fnParsed.year;
    yearSource = 'filename';
  } else {
    yearHint = DEFAULT_TARGET_YEAR;
    yearSource = 'fallback';
  }

  const hasExplicitYear = yearSource !== 'fallback';
  const periodText =
    periodParsed.matchedPeriodText ||
    a1Raw.replace(/\u3000/g, ' ').trim() ||
    (hasExplicitYear ? `${yearHint}年${month}月` : `${month}月`);

  // 2. Detect employeeName from A2 with Sheet1 tab & filename fallback
  const a2Raw = getCellText(sheet1.getCell('A2'));
  const directName = extractNameFromCellText(a2Raw);
  let employeeName: string;
  if (directName) {
    employeeName = directName;
  } else {
    employeeName = extractNameFallback(workbook, input.filename);
    anomalies.push({
      id: `M${pad2(month)}-MISSING_EMPLOYEE_NAME-A2`,
      type: 'MISSING_EMPLOYEE_NAME',
      severity: 'info',
      month,
      cellRef: 'A2',
      message: `${month}月 Sheet1!A2 未填写姓名，已自动回退识别为“${employeeName}”`,
    });
  }

  // 3. Parse R3:R10 (actual) across the 8 fixed ITEI_CATEGORIES
  const categoryActualDays = {} as Record<ITEICategoryId, number>;
  const categoryItemizedSumDays = {} as Record<ITEICategoryId, number | null>;
  const actualItems: RawWorkItem[] = [];

  for (const cat of ITEI_CATEGORIES) {
    const rowIdx = 2 + cat.id; // R3..R10
    const bRef = `B${rowIdx}`;
    const cRef = `C${rowIdx}`;
    const rawB = getCellText(sheet1.getCell(bRef));
    const cellDays = roundDays(getCellOptionalNumber(sheet1.getCell(cRef)) ?? 0);
    categoryActualDays[cat.id] = cellDays;

    const strippedB = stripCategoryHeader(rawB, cat.id);
    const segments = splitCellIntoRawSegments(strippedB);

    if (segments.length === 0) {
      categoryItemizedSumDays[cat.id] = null;
      if (cellDays > 0) {
        anomalies.push({
          id: `M${pad2(month)}-PHANTOM_HOURS-${bRef}`,
          type: 'PHANTOM_HOURS',
          severity: 'warning',
          month,
          categoryId: cat.id,
          cellRef: bRef,
          message: `${month}月 ${bRef}（${cat.name}）无工作内容文本，但 ${cRef} 填报了 ${cellDays} 天工时`,
          cellDays,
          itemizedSumDays: 0,
          recommendedDays: cellDays,
        });
      }
      continue;
    }

    const catParsedItems: RawWorkItem[] = [];
    segments.forEach((rawSeg, idx) => {
      const spanId = `M${pad2(month)}#actual.cat${cat.id}.i${idx}`;
      const { cleanedText, itemizedDays } = parseWorkdaysAndCleanText(rawSeg);
      const extractedTitleHint = extractTitleHint(cleanedText);
      const isTruncatedFragment = detectTruncatedFragment(cleanedText, itemizedDays, cellDays);

      const item: RawWorkItem = {
        spanId,
        month,
        sheetName: sheet1.name,
        cellRef: bRef,
        section: 'actual',
        categoryId: cat.id,
        itemIndex: idx,
        rawText: rawSeg,
        cleanedText,
        ...(extractedTitleHint ? { extractedTitleHint } : {}),
        itemizedDays,
        categoryCellDays: cellDays,
        isTruncatedFragment,
      };
      catParsedItems.push(item);
      actualItems.push(item);

      if (isTruncatedFragment) {
        anomalies.push({
          id: `M${pad2(month)}-TRUNCATED_FRAGMENT-${bRef}-i${idx}`,
          type: 'TRUNCATED_FRAGMENT',
          severity: 'warning',
          month,
          categoryId: cat.id,
          cellRef: bRef,
          spanId,
          message: `${month}月 ${bRef}（${cat.name}）检测到未写完的残缺片段：“${rawSeg}”`,
          cellDays,
        });
      }
    });

    const itemsWithDays = catParsedItems.filter((it) => it.itemizedDays !== null);
    if (itemsWithDays.length > 0) {
      const itemizedSum = roundDays(
        itemsWithDays.reduce((sum, it) => sum + (it.itemizedDays ?? 0), 0)
      );
      categoryItemizedSumDays[cat.id] = itemizedSum;

      if (Math.abs(itemizedSum - cellDays) > 0.01) {
        anomalies.push({
          id: `M${pad2(month)}-HOURS_MISMATCH-${bRef}`,
          type: 'HOURS_MISMATCH',
          severity: 'warning',
          month,
          categoryId: cat.id,
          cellRef: bRef,
          message: `${month}月 ${bRef}（${cat.name}）分项工时之和（${itemizedSum}天）与 ${cRef} 小计（${cellDays}天）不一致`,
          cellDays,
          itemizedSumDays: itemizedSum,
          recommendedDays: Math.max(itemizedSum, cellDays),
        });
      }
    } else {
      categoryItemizedSumDays[cat.id] = null;
    }
  }

  // 4. Verify C11 total vs sum(C3:C10)
  const computedCategorySumDays = roundDays(
    ITEI_CATEGORIES.reduce((acc, cat) => acc + categoryActualDays[cat.id], 0)
  );
  const c11Cell = sheet1.getCell('C11');
  const hasFormulaOnTotal = isFormulaCell(c11Cell);
  const c11Val = getCellOptionalNumber(c11Cell);
  const reportedTotalDays = roundDays(
    c11Val === null && hasFormulaOnTotal ? computedCategorySumDays : (c11Val ?? 0)
  );

  if (Math.abs(reportedTotalDays - computedCategorySumDays) > 0.01) {
    anomalies.push({
      id: `M${pad2(month)}-FORMULA_HARDCODE_DIFF-C11`,
      type: 'FORMULA_HARDCODE_DIFF',
      severity: 'warning',
      month,
      cellRef: 'C11',
      message: `${month}月 C11 合计值（${reportedTotalDays}天）与 C3:C10 分类累加和（${computedCategorySumDays}天）不一致`,
      cellDays: reportedTotalDays,
      itemizedSumDays: computedCategorySumDays,
      recommendedDays: computedCategorySumDays,
    });
  }

  // 5. Parse R13:R20 (plan) across the 8 fixed ITEI_CATEGORIES
  const planItems: RawWorkItem[] = [];
  for (const cat of ITEI_CATEGORIES) {
    const rowIdx = 12 + cat.id; // R13..R20
    const bRef = `B${rowIdx}`;
    const cRef = `C${rowIdx}`;
    const rawB = getCellText(sheet1.getCell(bRef));
    const planCellDays = roundDays(getCellOptionalNumber(sheet1.getCell(cRef)) ?? 0);

    const strippedB = stripCategoryHeader(rawB, cat.id);
    const segments = splitCellIntoRawSegments(strippedB);

    segments.forEach((rawSeg, idx) => {
      const spanId = `M${pad2(month)}#plan.cat${cat.id}.i${idx}`;
      const { cleanedText, itemizedDays } = parseWorkdaysAndCleanText(rawSeg);
      const extractedTitleHint = extractTitleHint(cleanedText);

      const item: RawWorkItem = {
        spanId,
        month,
        sheetName: sheet1.name,
        cellRef: bRef,
        section: 'plan',
        categoryId: cat.id,
        itemIndex: idx,
        rawText: rawSeg,
        cleanedText,
        ...(extractedTitleHint ? { extractedTitleHint } : {}),
        itemizedDays,
        categoryCellDays: planCellDays,
        isTruncatedFragment: false,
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
    periodText,
    monthSource,
    yearSource,
    fileHash,
    displayName: formatNormalizedReportDisplayName(employeeName, month),
    categoryActualDays,
    categoryItemizedSumDays,
    reportedTotalDays,
    computedCategorySumDays,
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
  const nextDisplayName = formatNormalizedReportDisplayName(report.employeeName, nextMonth);
  if (
    report.month === nextMonth &&
    report.yearHint === nextYearHint &&
    report.monthSource === nextSource &&
    report.displayName === nextDisplayName
  ) {
    return report;
  }

  const oldPrefix = `M${pad2(report.month)}`;
  const newPrefix = `M${pad2(nextMonth)}`;
  const oldLeadRe = new RegExp(`^${report.month}月`);

  const replacePrefix = (val: string): string =>
    val.startsWith(oldPrefix) ? `${newPrefix}${val.slice(oldPrefix.length)}` : val;

  return {
    ...report,
    month: nextMonth,
    yearHint: nextYearHint,
    monthSource: nextSource,
    displayName: nextDisplayName,
    actualItems: report.actualItems.map((it) => ({
      ...it,
      month: nextMonth,
      spanId: replacePrefix(it.spanId),
    })),
    planItems: report.planItems.map((it) => ({
      ...it,
      month: nextMonth,
      spanId: replacePrefix(it.spanId),
    })),
    projectRows: report.projectRows.map((row) => ({
      ...row,
      month: nextMonth,
    })),
    ipRows: report.ipRows.map((row) => ({
      ...row,
      month: nextMonth,
    })),
    anomalies: report.anomalies.map((anom) => ({
      ...anom,
      ...(anom.month === report.month ? { month: nextMonth } : {}),
      id: replacePrefix(anom.id),
      ...(anom.spanId ? { spanId: replacePrefix(anom.spanId) } : {}),
      message: anom.message.replace(oldLeadRe, `${nextMonth}月`),
    })),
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
    bucket.byMonth.set(cloned.month, cloned);
  });

  return Array.from(buckets.values()).map((bucket) => ({
    key: bucket.key,
    employeeName: bucket.employeeName,
    year: bucket.year,
    reports: Array.from(bucket.byMonth.values()).sort((a, b) => a.month - b.month),
  }));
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
        `检测到不同人员的月报混入（${Array.from(preDedupRealNames).join('、')}），请按人员分开处理以保证内容隔离`
      );
    }
    if (preDedupExplicitYears.size >= 2) {
      const yearsText = Array.from(preDedupExplicitYears)
        .sort((a, b) => a - b)
        .map((y) => `${y}年`)
        .join('、');
      throw new Error(`检测到不同年度的月报混入（${yearsText}），请按年度分开处理`);
    }
    if (
      normalizedTargetYear !== undefined &&
      preDedupExplicitYears.size === 1 &&
      !preDedupExplicitYears.has(normalizedTargetYear)
    ) {
      const actualYear = Array.from(preDedupExplicitYears)[0];
      throw new Error(
        `检测到月报所属年度（${actualYear}年）与目标年度（${normalizedTargetYear}年）不一致，请按年度分开处理`
      );
    }
  }

  const byMonth = new Map<number, MonthlyReportParsed>();
  const duplicateAnomalies: IngestionAnomaly[] = [...(options?.initialAnomalies ?? [])];

  for (const rep of inputReports) {
    const cloned: MonthlyReportParsed = {
      ...rep,
      anomalies: [...rep.anomalies],
    };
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

  const distinctRealNames = new Set<string>();
  const nameCounts = new Map<string, number>();
  const distinctExplicitYears = new Set<number>();
  const explicitYearCounts = new Map<number, number>();

  for (const r of reports) {
    const cleanedName = normalizeEmployeeName(r.employeeName);
    if (!isPlaceholderEmployeeName(cleanedName)) {
      distinctRealNames.add(cleanedName);
      nameCounts.set(cleanedName, (nameCounts.get(cleanedName) ?? 0) + 1);
    }
    if (hasExplicitReportYear(r) && Number.isFinite(r.yearHint) && r.yearHint > 0) {
      distinctExplicitYears.add(r.yearHint);
      explicitYearCounts.set(r.yearHint, (explicitYearCounts.get(r.yearHint) ?? 0) + 1);
    }
  }

  if (strictIsolation) {
    if (distinctRealNames.size >= 2) {
      throw new Error(
        `检测到不同人员的月报混入（${Array.from(distinctRealNames).join('、')}），请按人员分开处理以保证内容隔离`
      );
    }
    if (distinctExplicitYears.size >= 2) {
      const yearsText = Array.from(distinctExplicitYears)
        .sort((a, b) => a - b)
        .map((y) => `${y}年`)
        .join('、');
      throw new Error(`检测到不同年度的月报混入（${yearsText}），请按年度分开处理`);
    }
    if (
      normalizedTargetYear !== undefined &&
      distinctExplicitYears.size === 1 &&
      !distinctExplicitYears.has(normalizedTargetYear)
    ) {
      const actualYear = Array.from(distinctExplicitYears)[0];
      throw new Error(
        `检测到月报所属年度（${actualYear}年）与目标年度（${normalizedTargetYear}年）不一致，请按年度分开处理`
      );
    }
  }

  let year = normalizedTargetYear ?? DEFAULT_TARGET_YEAR;
  if (normalizedTargetYear === undefined && reports.length > 0) {
    if (explicitYearCounts.size > 0) {
      year = Array.from(explicitYearCounts.entries()).sort((a, b) => b[1] - a[1])[0][0];
    } else {
      const yearCounts = new Map<number, number>();
      for (const r of reports) {
        yearCounts.set(r.yearHint, (yearCounts.get(r.yearHint) ?? 0) + 1);
      }
      year = Array.from(yearCounts.entries()).sort((a, b) => b[1] - a[1])[0][0];
    }
  }

  const employeeName =
    nameCounts.size > 0
      ? Array.from(nameCounts.entries()).sort((a, b) => b[1] - a[1])[0][0]
      : '未知姓名';

  for (const r of reports) {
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

  if (missingMonths.length > 0) {
    allAnomalies.push({
      id: `BUNDLE-MISSING_MONTHS-${year}`,
      type: 'MISSING_MONTHS',
      severity: 'info',
      message: `${year}年度已导入 ${coveredMonths.length} 个月份，缺失月份：${missingMonths.join('、')}月`,
    });
  }

  return {
    year,
    employeeName,
    coveredMonths,
    missingMonths,
    reports,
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
  const duplicateAnomalies: IngestionAnomaly[] = [];
  const rawObservedReports: MonthlyReportParsed[] = [...(options?.seedReports ?? [])];

  for (const input of inputs) {
    const parsed = await parseMonthlyWorkbook(input);
    rawObservedReports.push(parsed);
  }

  const { uniqueReports: allObservedReports } = deduplicateReportsByFileHash(rawObservedReports);

  for (const parsed of allObservedReports) {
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

  return assembleIngestionBundleFromReports(Array.from(byMonth.values()), {
    targetYear,
    strictIsolation: options?.strictIsolation,
    initialAnomalies: duplicateAnomalies,
  });
}
