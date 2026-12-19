declare const __ITEI_CANVAS_STANDALONE__: boolean;
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import JSZip from 'jszip';
import {
  IconAlertCircle,
  IconX,
} from '@tabler/icons-react';
import {
  ITEI_CATEGORIES,
  type CanonicalAnnualLedger,
  type DisambiguationResult,
  type IngestionBundle,
  type ITEICategoryId,
  type LlmDisambiguationPatch,
  type LlmSynthesisPatch,
  type MonthlyFileInput,
  type MonthlyReportParsed,
  type PriorDocxBaseline,
  type RawWorkItem,
  type RevisionSegment,
  type UserMetaSupplement,
} from './core/contract';
import {
  computeFileBufferHash,
  deduplicateReportsByFileHash,
  formatNormalizedReportDisplayName,
  hasExplicitReportYear,
  isPlaceholderEmployeeName,
  parseMonthlyWorkbook,
  partitionReportsByEmployeeYear,
} from './core/ingest';
import {
  recomputeLedgerWithArbitrations,
  runAnnualSynthesisPipeline,
} from './core/pipeline';
import {
  applyLlmDisambiguationPatch,
  resolveClusterProjectId,
} from './core/disambiguate';
import { parsePriorAnnualDocx } from './core/priorDocxParser';
import {
  broadcastAccountSync,
  computeArbitrationEvidenceFingerprint,
  getTabSenderId,
  loadAccountWorkspaceState,
  normalizeAccountScope,
  purgeAccountWorkspaceState,
  resolveAnnualApiUrl,
  sanitizeConfirmedArbitrations,
  saveAccountWorkspaceState,
  subscribeAccountSync,
  type AccountSyncEvent,
  type PersistedAccountState,
  type PersistedMonthInlineDraft,
  type PersistedPartitionRecord,
  type PersistedSegmentOverride,
} from './core/accountStore';
import { loadBuiltinDemoMonthlyFiles } from './core/demoDataset';
import { exportAnnualXlsx } from './exporters/xlsxExporter';
import { exportAnnualDocx } from './exporters/docxExporter';
import { exportAnnualPptx } from './exporters/pptxExporter';
import {
  AppHeader,
  type AppHeaderViewer,
  type CanvasView,
  type PartitionOptionItem,
  type WorkspaceSaveStatus,
} from './ui/AppHeader';
import { EmptyImportLanding } from './ui/EmptyImportLanding';
import { DataCheckPanel, WorkbenchSidebar } from './ui/WorkbenchSidebar';
import { AssessmentWordView, type EditableDocField } from './ui/AssessmentWordView';
import { ExcelLedgerInlinePreview, PptxDeckInlinePreview } from './ui/SlideAndLedgerPreview';

type SegmentOverridePatch = PersistedSegmentOverride;

const DEFAULT_YEAR = 2026;
const MAX_OFFICE_FILE_BYTES = 20 * 1024 * 1024;
const MAX_SNAPSHOT_JSON_BYTES = 50 * 1024 * 1024;
const SNAPSHOT_UINT8_TAG = '__itei_uint8_b64__';
const ACTIVE_SUBJECT_STORAGE_KEY = 'itei-annual-active-subject';
const AUTO_SAVE_DEBOUNCE_MS = 180;

function uint8ToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('base64');
  }
  const CHUNK = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.byteLength; i += CHUNK) {
    const sub = bytes.subarray(i, i + CHUNK);
    parts.push(String.fromCharCode(...sub));
  }
  return btoa(parts.join(''));
}

function base64ToUint8(b64: string): Uint8Array {
  if (typeof Buffer !== 'undefined') {
    const buf = Buffer.from(b64, 'base64');
    return new Uint8Array(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength));
  }
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function snapshotJsonReplacer(_key: string, value: unknown): unknown {
  if (value instanceof Uint8Array) {
    return { [SNAPSHOT_UINT8_TAG]: uint8ToBase64(value) };
  }
  if (ArrayBuffer.isView(value) && !(value instanceof DataView)) {
    const view = new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
    return { [SNAPSHOT_UINT8_TAG]: uint8ToBase64(view) };
  }
  return value;
}

function snapshotJsonReviver(_key: string, value: unknown): unknown {
  if (value && typeof value === 'object' && !Array.isArray(value)) {
    const rec = value as Record<string, unknown>;
    if (typeof rec[SNAPSHOT_UINT8_TAG] === 'string' && Object.keys(rec).length === 1) {
      return base64ToUint8(rec[SNAPSHOT_UINT8_TAG] as string);
    }
  }
  return value;
}

function coerceSnapshotAttachmentBytes(raw: unknown): Uint8Array {
  if (raw instanceof Uint8Array) return raw;
  if (raw instanceof ArrayBuffer) return new Uint8Array(raw);
  if (Array.isArray(raw)) return new Uint8Array(raw);
  if (raw && typeof raw === 'object') {
    const rec = raw as Record<string, unknown>;
    if (typeof rec[SNAPSHOT_UINT8_TAG] === 'string') {
      return base64ToUint8(rec[SNAPSHOT_UINT8_TAG] as string);
    }
    const keys = Object.keys(rec);
    if (keys.length > 0 && keys.every((k) => /^\d+$/.test(k))) {
      const len = keys.reduce((max, k) => Math.max(max, Number(k) + 1), 0);
      const out = new Uint8Array(len);
      for (const k of keys) {
        out[Number(k)] = Number(rec[k]) & 0xff;
      }
      return out;
    }
  }
  return new Uint8Array(0);
}

function normalizeSnapshotLedgerAttachments(
  sourceLedger: CanonicalAnnualLedger,
): CanonicalAnnualLedger {
  const attachments = sourceLedger.meta?.attachments;
  if (!attachments || attachments.length === 0) return sourceLedger;
  return {
    ...sourceLedger,
    meta: {
      ...sourceLedger.meta,
      attachments: attachments.map((att) => ({
        ...att,
        data: coerceSnapshotAttachmentBytes(att.data),
      })),
    },
  };
}

interface AsyncGuardPayload {
  accountEpoch: number;
  workspaceEpoch: number;
  accountScope: string | null;
  partitionKey: string | null;
}

interface DuplicateFileNotice {
  incomingLabel: string;
  matchedDisplayName: string;
}

interface PendingMonthReplacement {
  id: string;
  partitionKey: string;
  month: number;
  existingDisplayName: string;
  incomingDisplayName: string;
  incomingFile: MonthlyFileInput;
  incomingReport: MonthlyReportParsed;
  guardToken?: string;
}

interface SavedPartitionWorkspace {
  key: string;
  label: string;
  employeeName: string;
  year: number;
  yearLocked: boolean;
  isFrozen: boolean;
  seedReports: MonthlyReportParsed[];
  monthlyFiles: MonthlyFileInput[];
  filesByMonth: Record<number, MonthlyFileInput>;
  priorFileName: string | null;
  priorBuffer: Uint8Array | null;
  priorBaseline: PriorDocxBaseline | null;
  meta: UserMetaSupplement;
  bundle: IngestionBundle | null;
  baseDisambiguation: DisambiguationResult | null;
  disambiguation: DisambiguationResult | null;
  selectedOptions: Record<string, string>;
  confirmedArbitrations: Record<string, string>;
  userDisambigPatches: LlmDisambiguationPatch[];
  llmDisambigPatch: LlmDisambiguationPatch | null;
  llmSynthPatch: LlmSynthesisPatch | null;
  docFieldOverrides: Partial<Record<EditableDocField, string>>;
  segmentOverrides: Record<string, SegmentOverridePatch>;
  draftsByMonth: Record<number, PersistedMonthInlineDraft>;
  ledger: CanonicalAnnualLedger | null;
}

function normalizeEmp(name?: string | null): string {
  return (name ?? '').replace(/[\u3000\s]+/g, '').trim();
}

function stripSpreadsheetExt(filename: string): string {
  return filename.replace(/\.xlsx?$/i, '');
}

function getDisplayNameForReport(
  report: MonthlyReportParsed,
  fallbackEmployeeName?: string,
): string {
  if (report.displayName && !/\.xlsx?$/i.test(report.displayName)) {
    return report.displayName;
  }
  return formatNormalizedReportDisplayName(
    report.employeeName || fallbackEmployeeName,
    report.month,
  );
}

function createDefaultMeta(year = DEFAULT_YEAR): UserMetaSupplement {
  return {
    year,
    employeeName: '',
    department: '传感与仪器中心',
    jobTitle: '工程师',
  };
}

function formatPartitionLabel(employeeName: string, year: number): string {
  const displayName = !isPlaceholderEmployeeName(employeeName) ? employeeName.trim() : '未填姓名';
  return `${displayName} · ${year} 年度`;
}

function getBufferByteLength(buf: ArrayBuffer | Uint8Array): number {
  return buf instanceof Uint8Array ? buf.byteLength : buf.byteLength;
}

function triggerBrowserDownload(bytes: Uint8Array, filename: string, mimeType: string): void {
  const blob = new Blob([new Uint8Array(bytes)], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

function shouldProbeWorkerApi(): boolean {
  if (typeof window === 'undefined') return false;
  const proto = window.location?.protocol ?? '';
  const host = window.location?.hostname ?? '';
  if (proto !== 'https:' && proto !== 'http:') return false;
  if (host.endsWith('sensor-cloud.org')) return true;
  const pathname = window.location?.pathname ?? '';
  if (pathname.startsWith('/annual')) return true;
  if (typeof (globalThis.fetch as unknown as { mock?: unknown })?.mock === 'object') return true;
  return false;
}

function getSegmentOverrideKey(seg: Pick<RevisionSegment, 'segmentId' | 'projectId'>): string {
  return seg.projectId ? `proj:${seg.projectId}` : seg.segmentId;
}

function applyPatchToRevisionSegment(
  seg: RevisionSegment,
  patch: SegmentOverridePatch,
): RevisionSegment {
  return {
    ...seg,
    ...(patch.mode !== undefined ? { mode: patch.mode } : {}),
    ...(patch.customText !== undefined ? { customText: patch.customText } : {}),
  };
}

function applyUserDocumentOverrides(
  baseLedger: CanonicalAnnualLedger,
  docOverrides: Partial<Record<EditableDocField, string>>,
  segOverrides: Record<string, SegmentOverridePatch>,
): CanonicalAnnualLedger {
  const docEntries = Object.entries(docOverrides) as Array<[EditableDocField, string | undefined]>;
  const hasDocOverrides = docEntries.some(([, v]) => v !== undefined);
  const hasSegOverrides = Object.keys(segOverrides).length > 0;
  if (!hasDocOverrides && !hasSegOverrides) return baseLedger;

  const nextDoc = { ...baseLedger.document };
  for (const [field, val] of docEntries) {
    if (val !== undefined) {
      nextDoc[field] = val;
    }
  }

  if (hasSegOverrides) {
    const projById = new Map(baseLedger.projects.map((p) => [p.projectId, p]));
    const overrideEntries = Object.entries(segOverrides);
    const nextCategorySegments = { ...nextDoc.categorySegments };
    for (const cat of ITEI_CATEGORIES) {
      const list = nextCategorySegments[cat.id];
      if (!list || list.length === 0) continue;
      nextCategorySegments[cat.id] = list.map((seg) => {
        const key = getSegmentOverrideKey(seg);
        let patch: SegmentOverridePatch | undefined =
          segOverrides[key] ?? segOverrides[seg.segmentId];

        if (!patch && seg.projectId) {
          const segSpanSet = new Set(seg.provenance.map((p) => p.spanId).filter(Boolean));
          const linkedProj = projById.get(seg.projectId);
          for (const sid of linkedProj?.allSourceSpanIds ?? []) {
            if (sid) segSpanSet.add(sid);
          }

          if (segSpanSet.size > 0) {
            let bestOverlap = 0;
            let bestPatch: SegmentOverridePatch | undefined;
            for (const [ovKey, cand] of overrideEntries) {
              if (ovKey.endsWith('-general') || !cand.anchorSpanIds || cand.anchorSpanIds.length === 0) {
                continue;
              }
              let overlap = 0;
              for (const anchorId of cand.anchorSpanIds) {
                if (segSpanSet.has(anchorId)) {
                  overlap += 1;
                }
              }
              if (overlap > bestOverlap) {
                bestOverlap = overlap;
                bestPatch = cand;
              }
            }
            if (bestOverlap > 0 && bestPatch) {
              patch = bestPatch;
            }
          }

          if (!patch && linkedProj) {
            for (const [ovKey, cand] of overrideEntries) {
              if (ovKey.endsWith('-general') || !cand.canonicalName) continue;
              if (
                cand.canonicalName === linkedProj.canonicalName ||
                linkedProj.aliases.includes(cand.canonicalName)
              ) {
                patch = cand;
                break;
              }
            }
          }
        }

        return patch ? applyPatchToRevisionSegment(seg, patch) : seg;
      });
    }
    nextDoc.categorySegments = nextCategorySegments;
  }

  return {
    ...baseLedger,
    document: nextDoc,
  };
}

function extractSegmentOverridesFromLedger(
  sourceLedger: CanonicalAnnualLedger,
): Record<string, SegmentOverridePatch> {
  const projById = new Map((sourceLedger.projects ?? []).map((p) => [p.projectId, p]));
  const extracted: Record<string, SegmentOverridePatch> = {};
  for (const cat of ITEI_CATEGORIES) {
    for (const seg of sourceLedger.document.categorySegments[cat.id] ?? []) {
      if (seg.mode === 'custom' || seg.mode === 'concise' || seg.mode === 'reverted') {
        const anchorSpanIds = seg.provenance.map((p) => p.spanId).filter(Boolean);
        const canonicalName = seg.projectId ? projById.get(seg.projectId)?.canonicalName : undefined;
        const patch: SegmentOverridePatch = {
          mode: seg.mode,
          ...(seg.customText !== undefined ? { customText: seg.customText } : {}),
          ...(anchorSpanIds.length > 0 ? { anchorSpanIds } : {}),
          ...(canonicalName ? { canonicalName } : {}),
        };
        extracted[getSegmentOverrideKey(seg)] = patch;
        extracted[seg.segmentId] = patch;
      }
    }
  }
  return extracted;
}

function countPendingArbitrations(
  targetLedger: CanonicalAnnualLedger | null | undefined,
  confirmedMap: Record<string, string> | undefined,
): number {
  if (!targetLedger || targetLedger.arbitrations.length === 0) return 0;
  const map = confirmedMap ?? {};
  let pending = 0;
  for (const arb of targetLedger.arbitrations) {
    if (map[arb.id] !== computeArbitrationEvidenceFingerprint(arb)) {
      pending += 1;
    }
  }
  return pending;
}

function toPersistedPartitionRecord(
  ws: SavedPartitionWorkspace,
  updatedAt: number,
): PersistedPartitionRecord {
  return {
    key: ws.key,
    label: ws.label,
    employeeName: ws.employeeName,
    year: ws.year,
    yearLocked: ws.yearLocked,
    isFrozen: ws.isFrozen,
    seedReports: ws.seedReports,
    monthlyFiles: ws.monthlyFiles,
    filesByMonth: ws.filesByMonth,
    priorFileName: ws.priorFileName,
    priorBuffer: ws.priorBuffer,
    priorBaseline: ws.priorBaseline,
    meta: ws.meta,
    bundle: ws.bundle,
    baseDisambiguation: ws.baseDisambiguation,
    disambiguation: ws.disambiguation,
    selectedOptions: ws.selectedOptions,
    confirmedArbitrations: { ...ws.confirmedArbitrations },
    userDisambigPatches: ws.userDisambigPatches,
    llmDisambigPatch: ws.llmDisambigPatch,
    llmSynthPatch: ws.llmSynthPatch,
    docFieldOverrides: { ...ws.docFieldOverrides },
    segmentOverrides: ws.segmentOverrides,
    draftsByMonth: ws.draftsByMonth ?? {},
    ledger: ws.ledger,
    updatedAt,
  };
}

function fromPersistedPartitionRecord(
  rec: PersistedPartitionRecord,
  legacyHasEnteredWorkbench = false,
): SavedPartitionWorkspace {
  return {
    key: rec.key,
    label: rec.label,
    employeeName: rec.employeeName,
    year: rec.year,
    yearLocked: Boolean(rec.yearLocked),
    isFrozen: rec.isFrozen !== undefined ? Boolean(rec.isFrozen) : legacyHasEnteredWorkbench,
    seedReports: rec.seedReports ?? [],
    monthlyFiles: rec.monthlyFiles ?? [],
    filesByMonth: rec.filesByMonth ?? {},
    priorFileName: rec.priorFileName ?? null,
    priorBuffer: rec.priorBuffer ?? null,
    priorBaseline: rec.priorBaseline ?? null,
    meta: rec.meta ?? createDefaultMeta(rec.year || DEFAULT_YEAR),
    bundle: rec.bundle ?? null,
    baseDisambiguation: rec.baseDisambiguation ?? null,
    disambiguation: rec.disambiguation ?? null,
    selectedOptions: rec.selectedOptions ?? {},
    confirmedArbitrations: sanitizeConfirmedArbitrations(rec.confirmedArbitrations),
    userDisambigPatches: rec.userDisambigPatches ?? [],
    llmDisambigPatch: rec.llmDisambigPatch ?? null,
    llmSynthPatch: rec.llmSynthPatch ?? null,
    docFieldOverrides: (rec.docFieldOverrides ?? {}) as Partial<Record<EditableDocField, string>>,
    segmentOverrides: rec.segmentOverrides ?? {},
    draftsByMonth: rec.draftsByMonth ?? {},
    ledger: rec.ledger ?? null,
  };
}

function resolvePatchAgainstClusters(
  clusters: DisambiguationResult['clusters'],
  patch: LlmDisambiguationPatch,
): LlmDisambiguationPatch {
  const resolvedMerges = patch.merges?.map((m) => {
    const extra = m as {
      anchorSpanIds?: string[];
      sourceAnchorSpanIds?: Record<string, string[]>;
      canonicalName?: string;
    };
    const resolvedSourceIds = m.sourceProjectIds.map((sid) => {
      const perSource =
        extra.sourceAnchorSpanIds?.[sid] ??
        (m.sourceProjectIds.length === 1 ? extra.anchorSpanIds : undefined);
      return (
        resolveClusterProjectId(clusters, {
          projectId: sid,
          anchorSpanIds: perSource,
          canonicalName: m.sourceProjectIds.length === 1 ? extra.canonicalName : undefined,
        }) ?? sid
      );
    });
    return {
      ...m,
      sourceProjectIds: resolvedSourceIds,
    };
  });

  const resolvedRenames = patch.renames?.map((r) => {
    const extra = r as {
      anchorSpanIds?: string[];
      previousCanonicalName?: string;
    };
    const resolvedId =
      resolveClusterProjectId(clusters, {
        projectId: r.projectId,
        anchorSpanIds: extra.anchorSpanIds,
        canonicalName: extra.previousCanonicalName,
      }) ?? r.projectId;
    return {
      ...r,
      projectId: resolvedId,
    };
  });

  return {
    ...patch,
    ...(resolvedMerges ? { merges: resolvedMerges } : {}),
    ...(resolvedRenames ? { renames: resolvedRenames } : {}),
  };
}

function synthesizeSeedReportsFromLegacyLedger(
  legacyLedger: CanonicalAnnualLedger,
): MonthlyReportParsed[] {
  const year = legacyLedger.meta.year || legacyLedger.document.coverYear || DEFAULT_YEAR;
  const employeeName =
    legacyLedger.meta.employeeName?.trim() ||
    legacyLedger.document.employeeName?.trim() ||
    '未知姓名';
  const coveredMonths = Array.from(
    new Set((legacyLedger.coveredMonths ?? []).filter((m) => m >= 1 && m <= 12)),
  ).sort((a, b) => a - b);

  return coveredMonths.map((month) => {
    const padMonth = String(month).padStart(2, '0');
    const categoryActualDays = {} as Record<ITEICategoryId, number>;
    const categoryItemizedSumDays = {} as Record<ITEICategoryId, number | null>;
    const itemsByCat = new Map<ITEICategoryId, RawWorkItem[]>();

    for (const cat of ITEI_CATEGORIES) {
      categoryActualDays[cat.id] = 0;
      categoryItemizedSumDays[cat.id] = null;
      itemsByCat.set(cat.id, []);
    }

    for (const proj of legacyLedger.projects ?? []) {
      const matrixEntries = Object.keys(proj.monthlyMatrix ?? {});
      const matrixCell = proj.monthlyMatrix?.[month];
      const activeByFallback =
        matrixEntries.length === 0 && (proj.activeMonths ?? []).includes(month);
      if (!matrixCell?.active && !activeByFallback) continue;

      const cid = proj.categoryId;
      const allocated = matrixCell?.active
        ? Math.round(matrixCell.allocatedDays * 100) / 100
        : Math.round((proj.totalDays / Math.max(1, proj.activeMonths.length)) * 100) / 100;
      const rawSummary = (
        matrixCell?.summaryText ||
        proj.finalMilestoneSummary ||
        proj.canonicalName
      ).trim();
      const hasNameInText =
        rawSummary.includes(proj.canonicalName) ||
        (Boolean(proj.shortCode) && rawSummary.includes(proj.shortCode!));
      const cleanedText = hasNameInText
        ? rawSummary
        : `【${proj.shortCode || proj.canonicalName}】${rawSummary}`;
      const list = itemsByCat.get(cid)!;
      const idx = list.length;
      const spanId =
        matrixCell?.sourceSpanIds?.[0] || `M${padMonth}#actual.cat${cid}.i${idx}`;

      list.push({
        spanId,
        month,
        sheetName: employeeName,
        cellRef: `B${2 + cid}`,
        section: 'actual',
        categoryId: cid,
        itemIndex: idx,
        rawText: `${cleanedText} - ${allocated}`,
        cleanedText,
        extractedTitleHint: proj.shortCode || proj.canonicalName,
        itemizedDays: allocated,
        categoryCellDays: 0,
        isTruncatedFragment: false,
      });
    }

    let computedSum = 0;
    const actualItems: RawWorkItem[] = [];

    for (const cat of ITEI_CATEGORIES) {
      const catItems = itemsByCat.get(cat.id)!;
      if (catItems.length > 0) {
        const sum =
          Math.round(
            catItems.reduce((acc, item) => acc + (item.itemizedDays ?? 0), 0) * 100,
          ) / 100;
        categoryActualDays[cat.id] = sum;
        categoryItemizedSumDays[cat.id] = sum;
        computedSum = Math.round((computedSum + sum) * 100) / 100;
        for (const item of catItems) {
          item.categoryCellDays = sum;
          actualItems.push(item);
        }
      }
    }

    if (actualItems.length === 0 && legacyLedger.totalAnnualDays > 0) {
      let bestCat: ITEICategoryId = 6;
      let maxDays = -1;
      for (const cat of ITEI_CATEGORIES) {
        const d = legacyLedger.categories[cat.id]?.reconciledDays ?? 0;
        if (d > maxDays) {
          maxDays = d;
          bestCat = cat.id;
        }
      }
      const fallbackDays =
        Math.round((legacyLedger.totalAnnualDays / Math.max(1, coveredMonths.length)) * 100) /
        100;
      categoryActualDays[bestCat] = fallbackDays;
      categoryItemizedSumDays[bestCat] = fallbackDays;
      computedSum = fallbackDays;
      actualItems.push({
        spanId: `M${padMonth}#actual.cat${bestCat}.i0`,
        month,
        sheetName: employeeName,
        cellRef: `B${2 + bestCat}`,
        section: 'actual',
        categoryId: bestCat,
        itemIndex: 0,
        rawText: `${ITEI_CATEGORIES[bestCat - 1].name}阶段工作记录 - ${fallbackDays}`,
        cleanedText: `${ITEI_CATEGORIES[bestCat - 1].name}阶段工作记录`,
        itemizedDays: fallbackDays,
        categoryCellDays: fallbackDays,
        isTruncatedFragment: false,
      });
    }

    return {
      month,
      yearHint: year,
      filename: `快照恢复_${year}年${padMonth}月.xlsx`,
      employeeName,
      periodText: `${year}年${month}月`,
      categoryActualDays,
      categoryItemizedSumDays,
      reportedTotalDays: computedSum,
      computedCategorySumDays: computedSum,
      hasFormulaOnTotal: true,
      actualItems,
      planItems: [],
      projectRows: (legacyLedger.projectSheetRecords ?? []).filter((r) => r.month === month),
      ipRows: (legacyLedger.ipRecords ?? []).filter((r) => r.month === month),
      anomalies: (legacyLedger.anomalies ?? []).filter((a) => a.month === month),
    };
  });
}

async function readApiErrorMessage(res: Response): Promise<string> {
  try {
    const payload = (await res.json()) as {
      error?: { message?: string } | string;
      message?: string;
    };
    if (typeof payload?.error === 'object' && payload.error?.message) {
      return payload.error.message;
    }
    if (typeof payload?.error === 'string' && payload.error) {
      return payload.error;
    }
    if (typeof payload?.message === 'string' && payload.message) {
      return payload.message;
    }
  } catch {
    // ignore non-JSON error body
  }
  return `HTTP ${res.status}`;
}

export function App(): JSX.Element {
  const [canvasView, setCanvasView] = useState<CanvasView>('word');
  const [dataCheckOpen, setDataCheckOpen] = useState<boolean>(false);
  const [confirmedArbitrations, setConfirmedArbitrations] = useState<Record<string, string>>({});
  const [saveStatus, setSaveStatus] = useState<WorkspaceSaveStatus>('idle');
  const [activeAnchorId, setActiveAnchorId] = useState<string>('itei-sec-duty');
  const [hasVisitedWorkbench, setHasVisitedWorkbench] = useState<boolean>(false);

  const initialScope =
    __ITEI_CANVAS_STANDALONE__ || !shouldProbeWorkerApi() ? 'local-offline' : null;
  const [accountScope, setAccountScope] = useState<string | null>(initialScope);
  const [hydratedScope, setHydratedScope] = useState<string | null>(null);

  const [activePartitionKey, setActivePartitionKey] = useState<string | null>(null);
  const [partitionsByKey, setPartitionsByKey] = useState<Record<string, SavedPartitionWorkspace>>(
    {},
  );
  const [yearLocked, setYearLocked] = useState<boolean>(false);
  const [isActiveFrozen, setIsActiveFrozen] = useState<boolean>(false);
  const [seedReports, setSeedReports] = useState<MonthlyReportParsed[]>([]);
  const [monthlyFiles, setMonthlyFiles] = useState<MonthlyFileInput[]>([]);
  const [filesByMonth, setFilesByMonth] = useState<Record<number, MonthlyFileInput>>({});
  const [priorFileName, setPriorFileName] = useState<string | null>(null);
  const [priorBuffer, setPriorBuffer] = useState<Uint8Array | null>(null);
  const [meta, setMeta] = useState<UserMetaSupplement>(createDefaultMeta);

  const [bundle, setBundle] = useState<IngestionBundle | null>(null);
  const [priorBaseline, setPriorBaseline] = useState<PriorDocxBaseline | null>(null);
  const [baseDisambiguation, setBaseDisambiguation] = useState<DisambiguationResult | null>(null);
  const [disambiguation, setDisambiguation] = useState<DisambiguationResult | null>(null);
  const [selectedOptions, setSelectedOptions] = useState<Record<string, string>>({});
  const [userDisambigPatches, setUserDisambigPatches] = useState<LlmDisambiguationPatch[]>([]);
  const [llmDisambigPatch, setLlmDisambigPatch] = useState<LlmDisambiguationPatch | null>(null);
  const [llmSynthPatch, setLlmSynthPatch] = useState<LlmSynthesisPatch | null>(null);
  const [docFieldOverrides, setDocFieldOverrides] = useState<
    Partial<Record<EditableDocField, string>>
  >({});
  const [segmentOverrides, setSegmentOverrides] = useState<Record<string, SegmentOverridePatch>>(
    {},
  );
  const [activeDraftsByMonth, setActiveDraftsByMonth] = useState<
    Record<number, PersistedMonthInlineDraft>
  >({});
  const [landingDraftsByMonth, setLandingDraftsByMonth] = useState<
    Record<number, PersistedMonthInlineDraft>
  >({});
  const [ledger, setLedger] = useState<CanonicalAnnualLedger | null>(null);
  const [hasEnteredWorkbench, setHasEnteredWorkbench] = useState<boolean>(false);

  const [viewer, setViewer] = useState<AppHeaderViewer | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [busyExport, setBusyExport] = useState<string | null>(null);
  const [llmStatus, setLlmStatus] = useState<'offline' | 'ready' | 'running'>('offline');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [invalidBatchFilenames, setInvalidBatchFilenames] = useState<string[]>([]);
  const [duplicateFileNotices, setDuplicateFileNotices] = useState<DuplicateFileNotice[]>([]);
  const [pendingMonthReplacements, setPendingMonthReplacements] = useState<
    PendingMonthReplacement[]
  >([]);

  const accountScopeRef = useRef<string | null>(initialScope);
  const hydratedScopeRef = useRef<string | null>(null);
  const accountEpochRef = useRef<number>(0);
  const workspaceEpochRef = useRef<number>(0);
  const userMutationSeqRef = useRef<number>(0);
  const viewerSubjectRef = useRef<string | null>(null);
  const isExplicitlyUnauthenticatedRef = useRef<boolean>(false);
  const activePartitionKeyRef = useRef<string | null>(null);
  const activeDraftsByMonthRef = useRef<Record<number, PersistedMonthInlineDraft>>({});
  const hasEnteredWorkbenchRef = useRef<boolean>(false);
  hasEnteredWorkbenchRef.current = hasEnteredWorkbench;
  const isApplyingHydrationRef = useRef<boolean>(false);
  const isProcessingRef = useRef<boolean>(false);
  const lastSavedAtRef = useRef<number>(0);
  const saveSeqRef = useRef<number>(0);
  const isMountedRef = useRef<boolean>(true);
  const saveTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const pendingSaveFlushRef = useRef<(() => void) | null>(null);
  const prevHydratedScopeTrackerRef = useRef<string | null>(null);
  const uploadQueueRef = useRef<Promise<void>>(Promise.resolve());
  const pendingUploadCountRef = useRef<number>(0);

  const liveUploadContextRef = useRef<{
    activePartitionKey: string | null;
    partitionsByKey: Record<string, SavedPartitionWorkspace>;
    activeSnapshot: SavedPartitionWorkspace | null;
    bundle: IngestionBundle | null;
    seedReports: MonthlyReportParsed[];
    filesByMonth: Record<number, MonthlyFileInput>;
    priorFileName: string | null;
    priorBuffer: Uint8Array | null;
    priorBaseline: PriorDocxBaseline | null;
    meta: UserMetaSupplement;
    yearLocked: boolean;
    selectedOptions: Record<string, string>;
    confirmedArbitrations: Record<string, string>;
    userDisambigPatches: LlmDisambiguationPatch[];
    llmDisambigPatch: LlmDisambiguationPatch | null;
    llmSynthPatch: LlmSynthesisPatch | null;
    docFieldOverrides: Partial<Record<EditableDocField, string>>;
    segmentOverrides: Record<string, SegmentOverridePatch>;
  }>({
    activePartitionKey: null,
    partitionsByKey: {},
    activeSnapshot: null,
    bundle: null,
    seedReports: [],
    filesByMonth: {},
    priorFileName: null,
    priorBuffer: null,
    priorBaseline: null,
    meta: createDefaultMeta(),
    yearLocked: false,
    selectedOptions: {},
    confirmedArbitrations: {},
    userDisambigPatches: [],
    llmDisambigPatch: null,
    llmSynthPatch: null,
    docFieldOverrides: {},
    segmentOverrides: {},
  });

  isProcessingRef.current = isProcessing;

  const cancelPendingAutoSave = useCallback(() => {
    if (saveTimerRef.current !== null) {
      clearTimeout(saveTimerRef.current);
      saveTimerRef.current = null;
    }
    pendingSaveFlushRef.current = null;
    saveSeqRef.current += 1;
  }, []);

  const updateActiveDraftsByMonth = useCallback(
    (updater: React.SetStateAction<Record<number, PersistedMonthInlineDraft>>) => {
      userMutationSeqRef.current += 1;
      const next =
        typeof updater === 'function' ? updater(activeDraftsByMonthRef.current) : updater;
      activeDraftsByMonthRef.current = next;
      setActiveDraftsByMonth(next);
    },
    [],
  );

  const updateLandingDraftsByMonth = useCallback(
    (updater: React.SetStateAction<Record<number, PersistedMonthInlineDraft>>) => {
      userMutationSeqRef.current += 1;
      setLandingDraftsByMonth(updater);
    },
    [],
  );

  const captureGuardToken = useCallback((): string => {
    userMutationSeqRef.current += 1;
    const payload: AsyncGuardPayload = {
      accountEpoch: accountEpochRef.current,
      workspaceEpoch: workspaceEpochRef.current,
      accountScope: accountScopeRef.current,
      partitionKey: activePartitionKeyRef.current,
    };
    return JSON.stringify(payload);
  }, []);

  const isGuardTokenValid = useCallback((guardToken?: string): boolean => {
    if (guardToken === undefined) return true;
    try {
      const parsed = JSON.parse(guardToken) as AsyncGuardPayload;
      if (parsed.accountEpoch !== accountEpochRef.current) return false;
      if (parsed.workspaceEpoch !== workspaceEpochRef.current) return false;
      if (parsed.accountScope !== null && accountScopeRef.current !== parsed.accountScope) {
        return false;
      }
      if (
        parsed.accountScope === null &&
        accountScopeRef.current === null &&
        isExplicitlyUnauthenticatedRef.current
      ) {
        return false;
      }
      return true;
    } catch {
      return false;
    }
  }, []);

  const clearWorkspaceStateInternal = useCallback(() => {
    workspaceEpochRef.current += 1;
    pendingUploadCountRef.current = 0;
    activePartitionKeyRef.current = null;
    activeDraftsByMonthRef.current = {};
    const cleanMeta = createDefaultMeta();
    liveUploadContextRef.current = {
      activePartitionKey: null,
      partitionsByKey: {},
      activeSnapshot: null,
      bundle: null,
      seedReports: [],
      filesByMonth: {},
      priorFileName: null,
      priorBuffer: null,
      priorBaseline: null,
      meta: cleanMeta,
      yearLocked: false,
      selectedOptions: {},
      confirmedArbitrations: {},
      userDisambigPatches: [],
      llmDisambigPatch: null,
      llmSynthPatch: null,
      docFieldOverrides: {},
      segmentOverrides: {},
    };
    setActivePartitionKey(null);
    setPartitionsByKey({});
    setYearLocked(false);
    setIsActiveFrozen(false);
    setSeedReports([]);
    setMonthlyFiles([]);
    setFilesByMonth({});
    setPriorFileName(null);
    setPriorBuffer(null);
    setPriorBaseline(null);
    setMeta(cleanMeta);
    setBundle(null);
    setBaseDisambiguation(null);
    setDisambiguation(null);
    setSelectedOptions({});
    setUserDisambigPatches([]);
    setLlmDisambigPatch(null);
    setLlmSynthPatch(null);
    setDocFieldOverrides({});
    setSegmentOverrides({});
    setActiveDraftsByMonth({});
    setLandingDraftsByMonth({});
    setLedger(null);
    hasEnteredWorkbenchRef.current = false;
    setHasEnteredWorkbench(false);
    setHasVisitedWorkbench(false);
    setCanvasView('word');
    setDataCheckOpen(false);
    setConfirmedArbitrations({});
    saveSeqRef.current += 1;
    setSaveStatus('idle');
    setActiveAnchorId('itei-sec-duty');
    setIsProcessing(false);
    setLlmStatus((prev) => (prev === 'running' ? 'ready' : prev));
    setErrorMessage(null);
    setInvalidBatchFilenames([]);
    setDuplicateFileNotices([]);
    setPendingMonthReplacements([]);
  }, []);

  useEffect(() => {
    if (typeof document !== 'undefined') {
      document.documentElement.setAttribute('data-theme', 'light');
    }
  }, []);

  useEffect(() => {
    if (!toastMessage) return;
    const timer = setTimeout(() => setToastMessage(null), 5000);
    return () => clearTimeout(timer);
  }, [toastMessage]);

  useEffect(() => {
    if (
      invalidBatchFilenames.length === 0 &&
      duplicateFileNotices.length === 0 &&
      pendingMonthReplacements.length === 0
    ) {
      return;
    }
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (invalidBatchFilenames.length > 0) {
          setInvalidBatchFilenames([]);
        } else if (duplicateFileNotices.length > 0) {
          setDuplicateFileNotices([]);
        } else if (pendingMonthReplacements.length > 0) {
          setPendingMonthReplacements((prev) => prev.slice(1));
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [invalidBatchFilenames.length, duplicateFileNotices.length, pendingMonthReplacements.length]);

  useEffect(() => {
    if (__ITEI_CANVAS_STANDALONE__ || !shouldProbeWorkerApi()) return;
    let cancelled = false;

    const probeHealth = () => {
      fetch(resolveAnnualApiUrl('/health'))
        .then(async (res) => {
          if (cancelled) return;
          if (!res.ok) {
            if (res.status === 401 || res.status === 403) {
              cancelPendingAutoSave();
              isExplicitlyUnauthenticatedRef.current = true;
              accountEpochRef.current += 1;
              userMutationSeqRef.current = 0;
              viewerSubjectRef.current = null;
              accountScopeRef.current = null;
              hydratedScopeRef.current = null;
              try {
                window.sessionStorage?.removeItem(ACTIVE_SUBJECT_STORAGE_KEY);
              } catch {
                // ignore sessionStorage errors
              }
              setAccountScope(null);
              setHydratedScope(null);
              clearWorkspaceStateInternal();
              setViewer({ authenticated: false });
            } else if (viewerSubjectRef.current === null && accountScopeRef.current === null) {
              accountScopeRef.current = 'local-offline';
              setAccountScope('local-offline');
            }
            return;
          }

          const data = (await res.json()) as {
            llmConfigured?: boolean;
            activeProvider?: string;
            viewer?: AppHeaderViewer;
          };
          if (cancelled) return;

          if (
            data.llmConfigured ||
            (data.activeProvider && data.activeProvider !== 'offline-deterministic')
          ) {
            setLlmStatus((prev) => (prev === 'running' ? prev : 'ready'));
          }

          if (data.viewer?.authenticated && data.viewer.subject) {
            isExplicitlyUnauthenticatedRef.current = false;
            const incomingSubject = data.viewer.subject;
            const nextScope = normalizeAccountScope(incomingSubject);
            let storedSubject: string | null = null;
            try {
              storedSubject = window.sessionStorage?.getItem(ACTIVE_SUBJECT_STORAGE_KEY) ?? null;
              window.sessionStorage?.setItem(ACTIVE_SUBJECT_STORAGE_KEY, incomingSubject);
            } catch {
              // ignore sessionStorage errors
            }
            const switchedAccount =
              (storedSubject !== null && storedSubject !== incomingSubject) ||
              (viewerSubjectRef.current !== null && viewerSubjectRef.current !== incomingSubject) ||
              (accountScopeRef.current !== null && accountScopeRef.current !== nextScope);

            if (switchedAccount) {
              cancelPendingAutoSave();
              accountEpochRef.current += 1;
              userMutationSeqRef.current = 0;
              hydratedScopeRef.current = null;
              setHydratedScope(null);
              clearWorkspaceStateInternal();
              setToastMessage('检测到登录账号切换，已隔离并清空上一账号的本地工作区。');
            }
            viewerSubjectRef.current = incomingSubject;
            accountScopeRef.current = nextScope;
            setAccountScope(nextScope);
            setViewer({
              authenticated: true,
              subject: incomingSubject,
              name: data.viewer.name,
              email: data.viewer.email,
            });
          } else if (data.viewer && data.viewer.authenticated === false) {
            cancelPendingAutoSave();
            isExplicitlyUnauthenticatedRef.current = true;
            accountEpochRef.current += 1;
            userMutationSeqRef.current = 0;
            viewerSubjectRef.current = null;
            accountScopeRef.current = null;
            hydratedScopeRef.current = null;
            try {
              window.sessionStorage?.removeItem(ACTIVE_SUBJECT_STORAGE_KEY);
            } catch {
              // ignore sessionStorage errors
            }
            setAccountScope(null);
            setHydratedScope(null);
            clearWorkspaceStateInternal();
            setViewer({ authenticated: false });
          } else if (viewerSubjectRef.current === null && accountScopeRef.current === null) {
            accountScopeRef.current = 'local-offline';
            setAccountScope('local-offline');
          }
        })
        .catch(() => {
          if (cancelled) return;
          if (viewerSubjectRef.current === null && accountScopeRef.current === null) {
            accountScopeRef.current = 'local-offline';
            setAccountScope('local-offline');
          }
        });
    };

    probeHealth();

    const onVisibilityChange = () => {
      if (typeof document !== 'undefined' && document.visibilityState === 'visible') {
        probeHealth();
      }
    };
    if (typeof document !== 'undefined') {
      document.addEventListener('visibilitychange', onVisibilityChange);
    }

    return () => {
      cancelled = true;
      if (typeof document !== 'undefined') {
        document.removeEventListener('visibilitychange', onVisibilityChange);
      }
    };
  }, [cancelPendingAutoSave, clearWorkspaceStateInternal]);

  const applyAllPatches = useCallback(
    (
      rawDis: DisambiguationResult,
      llmPatch: LlmDisambiguationPatch | null,
      manualPatches: LlmDisambiguationPatch[],
    ) => {
      let cur = rawDis;
      if (llmPatch) {
        cur = applyLlmDisambiguationPatch(
          cur,
          resolvePatchAgainstClusters(cur.clusters, llmPatch),
        );
      }
      for (const mp of manualPatches) {
        cur = applyLlmDisambiguationPatch(cur, resolvePatchAgainstClusters(cur.clusters, mp));
      }
      return cur;
    },
    [],
  );

  const snapshotCurrentActiveWorkspace = useCallback((): SavedPartitionWorkspace | null => {
    if (!activePartitionKey || (!ledger && !bundle && seedReports.length === 0)) {
      return null;
    }
    const empName = meta.employeeName || bundle?.employeeName || '未填姓名';
    const yr = meta.year || bundle?.year || DEFAULT_YEAR;
    return {
      key: activePartitionKey,
      label: formatPartitionLabel(empName, yr),
      employeeName: empName,
      year: yr,
      yearLocked,
      isFrozen: isActiveFrozen,
      seedReports,
      monthlyFiles,
      filesByMonth,
      priorFileName,
      priorBuffer,
      priorBaseline,
      meta,
      bundle,
      baseDisambiguation,
      disambiguation,
      selectedOptions,
      confirmedArbitrations,
      userDisambigPatches,
      llmDisambigPatch,
      llmSynthPatch,
      docFieldOverrides,
      segmentOverrides,
      draftsByMonth: activeDraftsByMonthRef.current,
      ledger,
    };
  }, [
    activePartitionKey,
    ledger,
    bundle,
    seedReports,
    meta,
    yearLocked,
    isActiveFrozen,
    monthlyFiles,
    filesByMonth,
    priorFileName,
    priorBuffer,
    priorBaseline,
    baseDisambiguation,
    disambiguation,
    selectedOptions,
    confirmedArbitrations,
    userDisambigPatches,
    llmDisambigPatch,
    llmSynthPatch,
    docFieldOverrides,
    segmentOverrides,
    activeDraftsByMonth,
  ]);

  const applyPartitionToActiveState = useCallback((ws: SavedPartitionWorkspace) => {
    const nextDrafts = ws.draftsByMonth ?? {};
    const nextConfirmed = ws.confirmedArbitrations ?? {};
    activePartitionKeyRef.current = ws.key;
    activeDraftsByMonthRef.current = nextDrafts;
    hasEnteredWorkbenchRef.current = ws.isFrozen;
    liveUploadContextRef.current = {
      ...liveUploadContextRef.current,
      activePartitionKey: ws.key,
      activeSnapshot: ws,
      bundle: ws.bundle,
      seedReports: ws.seedReports,
      filesByMonth: ws.filesByMonth,
      priorFileName: ws.priorFileName,
      priorBuffer: ws.priorBuffer,
      priorBaseline: ws.priorBaseline,
      meta: ws.meta,
      yearLocked: ws.yearLocked,
      selectedOptions: ws.selectedOptions,
      confirmedArbitrations: nextConfirmed,
      userDisambigPatches: ws.userDisambigPatches,
      llmDisambigPatch: ws.llmDisambigPatch,
      llmSynthPatch: ws.llmSynthPatch,
      docFieldOverrides: ws.docFieldOverrides,
      segmentOverrides: ws.segmentOverrides,
    };
    setActivePartitionKey(ws.key);
    setYearLocked(ws.yearLocked);
    setIsActiveFrozen(ws.isFrozen);
    setHasEnteredWorkbench(ws.isFrozen);
    setHasVisitedWorkbench(ws.isFrozen);
    setSeedReports(ws.seedReports);
    setMonthlyFiles(ws.monthlyFiles);
    setFilesByMonth(ws.filesByMonth);
    setPriorFileName(ws.priorFileName);
    setPriorBuffer(ws.priorBuffer);
    setPriorBaseline(ws.priorBaseline);
    setMeta(ws.meta);
    setBundle(ws.bundle);
    setBaseDisambiguation(ws.baseDisambiguation);
    setDisambiguation(ws.disambiguation);
    setSelectedOptions(ws.selectedOptions);
    setConfirmedArbitrations(nextConfirmed);
    setUserDisambigPatches(ws.userDisambigPatches);
    setLlmDisambigPatch(ws.llmDisambigPatch);
    setLlmSynthPatch(ws.llmSynthPatch);
    setDocFieldOverrides(ws.docFieldOverrides);
    setSegmentOverrides(ws.segmentOverrides);
    setActiveDraftsByMonth(nextDrafts);
    setLedger(ws.ledger);
  }, []);

  // Hydrate per-account IndexedDB workspace once auth-first accountScope resolves
  useEffect(() => {
    accountScopeRef.current = accountScope;
    if (!accountScope) {
      hydratedScopeRef.current = null;
      setHydratedScope(null);
      prevHydratedScopeTrackerRef.current = null;
      saveSeqRef.current += 1;
      setSaveStatus('idle');
      return;
    }

    const targetScope = accountScope;
    if (
      prevHydratedScopeTrackerRef.current !== null &&
      prevHydratedScopeTrackerRef.current !== targetScope
    ) {
      cancelPendingAutoSave();
      userMutationSeqRef.current = 0;
      clearWorkspaceStateInternal();
    }
    prevHydratedScopeTrackerRef.current = targetScope;
    hydratedScopeRef.current = null;
    setHydratedScope(null);

    const hydrateEpoch = workspaceEpochRef.current;
    const hydrateAccountEpoch = accountEpochRef.current;
    const startMutationSeq = userMutationSeqRef.current;
    let cancelled = false;

    void loadAccountWorkspaceState(targetScope)
      .then((persisted) => {
        if (cancelled) return;
        if (
          accountScopeRef.current !== targetScope ||
          accountEpochRef.current !== hydrateAccountEpoch
        ) {
          return;
        }
        if (
          persisted &&
          workspaceEpochRef.current === hydrateEpoch &&
          userMutationSeqRef.current === startMutationSeq
        ) {
          const legacyEntered = Boolean(persisted.hasEnteredWorkbench);
          const restoredPartitions: Record<string, SavedPartitionWorkspace> = {};
          for (const [k, rec] of Object.entries(persisted.partitionsByKey ?? {})) {
            restoredPartitions[k] = fromPersistedPartitionRecord(rec, legacyEntered);
          }
          const restoredLandingDrafts = persisted.landingDraftsByMonth ?? {};
          const restoredKeys = Object.keys(restoredPartitions);
          if (restoredKeys.length > 0 || Object.keys(restoredLandingDrafts).length > 0) {
            isApplyingHydrationRef.current = true;
            lastSavedAtRef.current = persisted.updatedAt ?? 0;
            setLandingDraftsByMonth(restoredLandingDrafts);
            if (restoredKeys.length > 0) {
              const chosenKey =
                persisted.activePartitionKey && restoredPartitions[persisted.activePartitionKey]
                  ? persisted.activePartitionKey
                  : restoredKeys[0];
              const chosenWs = restoredPartitions[chosenKey];
              setDataCheckOpen(
                chosenWs.isFrozen &&
                  countPendingArbitrations(chosenWs.ledger, chosenWs.confirmedArbitrations) > 0,
              );
              setPartitionsByKey(restoredPartitions);
              applyPartitionToActiveState(chosenWs);
              setSaveStatus('saved');
            }
          }
        }
        hydratedScopeRef.current = targetScope;
        setHydratedScope(targetScope);
      })
      .catch(() => {
        if (cancelled) return;
        if (accountScopeRef.current === targetScope) {
          hydratedScopeRef.current = targetScope;
          setHydratedScope(targetScope);
        }
      });

    return () => {
      cancelled = true;
    };
  }, [accountScope, cancelPendingAutoSave, clearWorkspaceStateInternal, applyPartitionToActiveState]);

  // Cross-tab BroadcastChannel sync for per-account purge & workspace updates
  useEffect(() => {
    const unsubscribe = subscribeAccountSync((ev: AccountSyncEvent) => {
      if (!accountScopeRef.current || ev.accountScope !== accountScopeRef.current) {
        return;
      }
      if (ev.type === 'ACCOUNT_CLEARED') {
        cancelPendingAutoSave();
        accountEpochRef.current += 1;
        userMutationSeqRef.current = 0;
        clearWorkspaceStateInternal();
        setToastMessage('当前账号的本机工作区缓存已在其他标签页清空。');
      } else if (ev.type === 'ACCOUNT_UPDATED') {
        if (
          ev.updatedAt > lastSavedAtRef.current &&
          !isProcessingRef.current &&
          saveTimerRef.current === null
        ) {
          const targetScope = accountScopeRef.current;
          const syncEpoch = workspaceEpochRef.current;
          const syncMutationSeq = userMutationSeqRef.current;
          void loadAccountWorkspaceState(targetScope).then((persisted) => {
            if (
              !persisted ||
              accountScopeRef.current !== targetScope ||
              workspaceEpochRef.current !== syncEpoch ||
              userMutationSeqRef.current !== syncMutationSeq ||
              saveTimerRef.current !== null ||
              isProcessingRef.current
            ) {
              return;
            }
            isApplyingHydrationRef.current = true;
            queueMicrotask(() => {
              isApplyingHydrationRef.current = false;
            });
            lastSavedAtRef.current = persisted.updatedAt;
            const legacyEntered = Boolean(persisted.hasEnteredWorkbench);
            const restoredPartitions: Record<string, SavedPartitionWorkspace> = {};
            for (const [k, rec] of Object.entries(persisted.partitionsByKey ?? {})) {
              restoredPartitions[k] = fromPersistedPartitionRecord(rec, legacyEntered);
            }
            const restoredLandingDrafts = persisted.landingDraftsByMonth ?? {};
            const restoredKeys = Object.keys(restoredPartitions);
            if (restoredKeys.length > 0) {
              const chosenKey =
                persisted.activePartitionKey && restoredPartitions[persisted.activePartitionKey]
                  ? persisted.activePartitionKey
                  : restoredKeys[0];
              const chosenWs = restoredPartitions[chosenKey];
              setDataCheckOpen(
                chosenWs.isFrozen &&
                  countPendingArbitrations(chosenWs.ledger, chosenWs.confirmedArbitrations) > 0,
              );
              setPartitionsByKey(restoredPartitions);
              applyPartitionToActiveState(chosenWs);
              setLandingDraftsByMonth(restoredLandingDrafts);
              setSaveStatus('saved');
            } else {
              clearWorkspaceStateInternal();
              setLandingDraftsByMonth(restoredLandingDrafts);
            }
          });
        }
      }
    });
    return unsubscribe;
  }, [cancelPendingAutoSave, clearWorkspaceStateInternal, applyPartitionToActiveState]);

  const latestPersistInputsRef = useRef<{
    activePartitionKey: string | null;
    partitionsByKey: Record<string, SavedPartitionWorkspace>;
    activeSnapshot: SavedPartitionWorkspace | null;
    landingDraftsByMonth: Record<number, PersistedMonthInlineDraft>;
    hasEnteredWorkbench: boolean;
  }>({
    activePartitionKey: null,
    partitionsByKey: {},
    activeSnapshot: null,
    landingDraftsByMonth: {},
    hasEnteredWorkbench: false,
  });

  const activeWorkspaceSnapshotForRefs = snapshotCurrentActiveWorkspace();

  latestPersistInputsRef.current = {
    activePartitionKey,
    partitionsByKey,
    activeSnapshot: activeWorkspaceSnapshotForRefs,
    landingDraftsByMonth,
    hasEnteredWorkbench,
  };

  liveUploadContextRef.current = {
    activePartitionKey,
    partitionsByKey,
    activeSnapshot: activeWorkspaceSnapshotForRefs,
    bundle,
    seedReports,
    filesByMonth,
    priorFileName,
    priorBuffer,
    priorBaseline,
    meta,
    yearLocked,
    selectedOptions,
    confirmedArbitrations,
    userDisambigPatches,
    llmDisambigPatch,
    llmSynthPatch,
    docFieldOverrides,
    segmentOverrides,
  };

  const executePersistWorkspace = useCallback((targetScope: string) => {
    if (
      accountScopeRef.current !== targetScope ||
      hydratedScopeRef.current !== targetScope
    ) {
      return;
    }
    const snap = latestPersistInputsRef.current;
    const mergedPartitions: Record<string, SavedPartitionWorkspace> = {
      ...snap.partitionsByKey,
      ...(snap.activeSnapshot ? { [snap.activeSnapshot.key]: snap.activeSnapshot } : {}),
    };
    const now = Date.now();
    const persistedMap: Record<string, PersistedPartitionRecord> = {};
    for (const [k, ws] of Object.entries(mergedPartitions)) {
      persistedMap[k] = toPersistedPartitionRecord(ws, now);
    }
    const payload: PersistedAccountState = {
      schemaVersion: 1,
      accountScope: targetScope,
      activePartitionKey: snap.activePartitionKey,
      partitionsByKey: persistedMap,
      landingDraftsByMonth: snap.landingDraftsByMonth,
      hasEnteredWorkbench: snap.hasEnteredWorkbench,
      updatedAt: now,
    };
    const thisSeq = ++saveSeqRef.current;
    if (isMountedRef.current) {
      setSaveStatus('saving');
    }
    void saveAccountWorkspaceState(payload).then((ok) => {
      if (saveSeqRef.current !== thisSeq || accountScopeRef.current !== targetScope) {
        return;
      }
      if (ok) {
        lastSavedAtRef.current = now;
        if (isMountedRef.current) {
          setSaveStatus('saved');
        }
        broadcastAccountSync({
          type: 'ACCOUNT_UPDATED',
          accountScope: targetScope,
          updatedAt: now,
          senderId: getTabSenderId(),
        });
      } else if (isMountedRef.current) {
        setSaveStatus('failed');
      }
    });
  }, []);

  const handleRetrySave = useCallback(() => {
    const scope = accountScopeRef.current;
    if (!scope || hydratedScopeRef.current !== scope) return;
    if (saveTimerRef.current !== null) {
      clearTimeout(saveTimerRef.current);
      saveTimerRef.current = null;
    }
    pendingSaveFlushRef.current = null;
    executePersistWorkspace(scope);
  }, [executePersistWorkspace]);

  // Debounced auto-save to per-account IndexedDB once hydration settles
  useEffect(() => {
    if (!accountScope || hydratedScope !== accountScope) return;
    if (isApplyingHydrationRef.current) {
      isApplyingHydrationRef.current = false;
      return;
    }

    const hasAnyState =
      Object.keys(partitionsByKey).length > 0 ||
      activePartitionKey !== null ||
      ledger !== null ||
      bundle !== null ||
      priorBaseline !== null ||
      priorBuffer !== null ||
      Object.keys(landingDraftsByMonth).length > 0 ||
      Object.keys(activeDraftsByMonth).length > 0;

    if (!hasAnyState && userMutationSeqRef.current === 0) {
      return;
    }

    const targetScope = accountScope;
    const performSave = () => {
      saveTimerRef.current = null;
      pendingSaveFlushRef.current = null;
      executePersistWorkspace(targetScope);
    };

    if (saveTimerRef.current !== null) {
      clearTimeout(saveTimerRef.current);
    }
    saveSeqRef.current += 1;
    setSaveStatus('saving');
    pendingSaveFlushRef.current = performSave;
    saveTimerRef.current = setTimeout(performSave, AUTO_SAVE_DEBOUNCE_MS);
  }, [
    accountScope,
    hydratedScope,
    activePartitionKey,
    partitionsByKey,
    yearLocked,
    isActiveFrozen,
    seedReports,
    monthlyFiles,
    filesByMonth,
    priorFileName,
    priorBuffer,
    priorBaseline,
    meta,
    bundle,
    baseDisambiguation,
    disambiguation,
    selectedOptions,
    confirmedArbitrations,
    userDisambigPatches,
    llmDisambigPatch,
    llmSynthPatch,
    docFieldOverrides,
    segmentOverrides,
    activeDraftsByMonth,
    landingDraftsByMonth,
    hasEnteredWorkbench,
    ledger,
    executePersistWorkspace,
  ]);

  useEffect(() => {
    isMountedRef.current = true;
    return () => {
      isMountedRef.current = false;
      if (saveTimerRef.current !== null) {
        clearTimeout(saveTimerRef.current);
        saveTimerRef.current = null;
      }
      if (pendingSaveFlushRef.current) {
        const flush = pendingSaveFlushRef.current;
        pendingSaveFlushRef.current = null;
        flush();
      }
    };
  }, []);

  const buildWorkspaceFromInputs = useCallback(
    async (params: {
      key: string;
      partitionEmployeeName: string;
      partitionYear: number;
      isFrozen?: boolean;
      nextSeedReports: MonthlyReportParsed[];
      nextMonthlyFiles: MonthlyFileInput[];
      nextFilesByMonth: Record<number, MonthlyFileInput>;
      nextPriorFileName: string | null;
      nextPriorBuf: Uint8Array | null;
      nextPriorBaseline: PriorDocxBaseline | null;
      metaHint: UserMetaSupplement;
      nextYearLocked: boolean;
      existingSelections: Record<string, string>;
      existingConfirmedArbitrations: Record<string, string>;
      manualPatches: LlmDisambiguationPatch[];
      activeLlmDisPatch: LlmDisambiguationPatch | null;
      activeLlmSynPatch: LlmSynthesisPatch | null;
      activeDocOverrides: Partial<Record<EditableDocField, string>>;
      activeSegOverrides: Record<string, SegmentOverridePatch>;
      activeDrafts: Record<number, PersistedMonthInlineDraft>;
    }): Promise<SavedPartitionWorkspace> => {
      const effectiveMetaHint: UserMetaSupplement = {
        ...params.metaHint,
        year: params.partitionYear,
        employeeName: !isPlaceholderEmployeeName(params.metaHint.employeeName)
          ? params.metaHint.employeeName
          : !isPlaceholderEmployeeName(params.partitionEmployeeName)
            ? params.partitionEmployeeName
            : '',
      };

      const state = await runAnnualSynthesisPipeline({
        monthlyFiles: params.nextMonthlyFiles,
        seedReports: params.nextSeedReports,
        priorDocxBuffer: params.nextPriorBuf,
        priorBaseline: params.nextPriorBaseline,
        metaOverrides: effectiveMetaHint,
        llmDisambiguationPatch: null,
        llmSynthesisPatch: params.activeLlmSynPatch,
      });

      const patchedDis = applyAllPatches(
        state.disambiguation,
        params.activeLlmDisPatch,
        params.manualPatches,
      );
      const initSelections: Record<string, string> = {};
      for (const arb of patchedDis.arbitrations) {
        initSelections[arb.id] =
          params.existingSelections[arb.id] || arb.selectedOptionId || arb.recommendedOptionId;
      }

      const rawLedger = recomputeLedgerWithArbitrations({
        bundle: state.bundle,
        disambiguation: patchedDis,
        meta: state.resolvedMeta,
        priorBaseline: state.priorBaseline,
        selectedOptions: initSelections,
        llmSynthesisPatch: params.activeLlmSynPatch,
      });

      const overriddenLedger = applyUserDocumentOverrides(
        rawLedger,
        params.activeDocOverrides,
        params.activeSegOverrides,
      );

      const nextConfirmedArbitrations: Record<string, string> = {};
      for (const arb of overriddenLedger.arbitrations) {
        const fp = computeArbitrationEvidenceFingerprint(arb);
        if (params.existingConfirmedArbitrations[arb.id] === fp) {
          nextConfirmedArbitrations[arb.id] = fp;
        }
      }

      const finalEmpName = state.resolvedMeta.employeeName || params.partitionEmployeeName;
      const finalYear = state.resolvedMeta.year || params.partitionYear;

      return {
        key: params.key,
        label: formatPartitionLabel(finalEmpName, finalYear),
        employeeName: finalEmpName,
        year: finalYear,
        yearLocked: params.nextYearLocked,
        isFrozen: Boolean(params.isFrozen),
        seedReports: params.nextSeedReports,
        monthlyFiles: params.nextMonthlyFiles,
        filesByMonth: params.nextFilesByMonth,
        priorFileName: params.nextPriorFileName,
        priorBuffer: params.nextPriorBuf,
        priorBaseline: state.priorBaseline,
        meta: state.resolvedMeta,
        bundle: state.bundle,
        baseDisambiguation: state.disambiguation,
        disambiguation: patchedDis,
        selectedOptions: initSelections,
        confirmedArbitrations: nextConfirmedArbitrations,
        userDisambigPatches: params.manualPatches,
        llmDisambigPatch: params.activeLlmDisPatch,
        llmSynthPatch: params.activeLlmSynPatch,
        docFieldOverrides: params.activeDocOverrides,
        segmentOverrides: params.activeSegOverrides,
        draftsByMonth: params.activeDrafts,
        ledger: overriddenLedger,
      };
    },
    [applyAllPatches],
  );

  const ingestAndBuild = useCallback(
    async (params: {
      nextSeedReports: MonthlyReportParsed[];
      nextMonthlyFiles: MonthlyFileInput[];
      nextFilesByMonth: Record<number, MonthlyFileInput>;
      nextPriorFileName: string | null;
      nextPriorBuf: Uint8Array | null;
      nextPriorBaseline: PriorDocxBaseline | null;
      metaHint: UserMetaSupplement;
      nextYearLocked: boolean;
      patchesOverride?: LlmDisambiguationPatch[];
      cleanContext?: boolean;
      preservePartitionYear?: boolean;
    }): Promise<boolean> => {
      setErrorMessage(null);
      userMutationSeqRef.current += 1;
      const reqEpoch = workspaceEpochRef.current;

      if (params.nextMonthlyFiles.length === 0 && params.nextSeedReports.length === 0) {
        if (activePartitionKey && Object.keys(partitionsByKey).length > 1) {
          const nextMap = { ...partitionsByKey };
          delete nextMap[activePartitionKey];
          const remainingKeys = Object.keys(nextMap);
          setPartitionsByKey(nextMap);
          if (remainingKeys.length > 0) {
            applyPartitionToActiveState(nextMap[remainingKeys[0]]);
            return true;
          }
        }
        clearWorkspaceStateInternal();
        return true;
      }

      setIsProcessing(true);
      try {
        const useClean = params.cleanContext === true;
        const establishedYear =
          !useClean && (params.preservePartitionYear || params.nextYearLocked)
            ? (bundle?.year ?? params.metaHint.year)
            : 0;
        const targetYear = establishedYear || params.metaHint.year;
        const built = await buildWorkspaceFromInputs({
          key:
            activePartitionKey ??
            `${params.metaHint.employeeName || '未填姓名'}::${targetYear || DEFAULT_YEAR}`,
          partitionEmployeeName: params.metaHint.employeeName,
          partitionYear: establishedYear,
          nextSeedReports: params.nextSeedReports,
          nextMonthlyFiles: params.nextMonthlyFiles,
          nextFilesByMonth: params.nextFilesByMonth,
          nextPriorFileName: params.nextPriorFileName,
          nextPriorBuf: params.nextPriorBuf,
          nextPriorBaseline: useClean ? null : params.nextPriorBaseline,
          metaHint: params.metaHint,
          nextYearLocked: params.nextYearLocked,
          existingSelections: useClean ? {} : selectedOptions,
          existingConfirmedArbitrations: useClean ? {} : confirmedArbitrations,
          manualPatches: params.patchesOverride ?? (useClean ? [] : userDisambigPatches),
          activeLlmDisPatch: useClean ? null : llmDisambigPatch,
          activeLlmSynPatch: useClean ? null : llmSynthPatch,
          activeDocOverrides: useClean ? {} : docFieldOverrides,
          activeSegOverrides: useClean ? {} : segmentOverrides,
          activeDrafts: useClean ? {} : activeDraftsByMonthRef.current,
        });

        if (workspaceEpochRef.current !== reqEpoch) return false;

        const canonicalKey = `${
          !isPlaceholderEmployeeName(built.bundle?.employeeName)
            ? built.bundle!.employeeName
            : !isPlaceholderEmployeeName(built.meta.employeeName)
              ? built.meta.employeeName
              : '未填姓名'
        }::${built.bundle?.year || built.meta.year || DEFAULT_YEAR}`;

        const existingPartitionsSnapshot = {
          ...partitionsByKey,
          ...liveUploadContextRef.current.partitionsByKey,
        };
        const hasKeyCollision =
          !useClean &&
          Boolean(activePartitionKey) &&
          activePartitionKey !== canonicalKey &&
          Boolean(existingPartitionsSnapshot[canonicalKey]);
        const safePartitionKey =
          hasKeyCollision && activePartitionKey ? activePartitionKey : canonicalKey;

        const finalizedWs: SavedPartitionWorkspace = {
          ...built,
          key: safePartitionKey,
          label: formatPartitionLabel(built.meta.employeeName, built.meta.year),
        };

        applyPartitionToActiveState(finalizedWs);
        if (
          hasEnteredWorkbenchRef.current &&
          countPendingArbitrations(finalizedWs.ledger, finalizedWs.confirmedArbitrations) > 0
        ) {
          setDataCheckOpen(true);
        }
        setPartitionsByKey((prev) => {
          if (useClean || Object.keys(prev).length <= 1) {
            return { [safePartitionKey]: finalizedWs };
          }
          const next = { ...prev };
          if (activePartitionKey && activePartitionKey !== safePartitionKey) {
            if (prev[safePartitionKey]) {
              next[activePartitionKey] = { ...finalizedWs, key: activePartitionKey };
              return next;
            }
            delete next[activePartitionKey];
          }
          next[safePartitionKey] = finalizedWs;
          return next;
        });
        return true;
      } catch (err) {
        if (workspaceEpochRef.current === reqEpoch) {
          setErrorMessage(
            err instanceof Error ? err.message : '月度考评表解析失败，请检查文件格式',
          );
        }
        return false;
      } finally {
        if (workspaceEpochRef.current === reqEpoch) {
          setIsProcessing(false);
        }
      }
    },
    [
      activePartitionKey,
      partitionsByKey,
      applyPartitionToActiveState,
      clearWorkspaceStateInternal,
      bundle,
      buildWorkspaceFromInputs,
      selectedOptions,
      confirmedArbitrations,
      userDisambigPatches,
      llmDisambigPatch,
      llmSynthPatch,
      docFieldOverrides,
      segmentOverrides,
    ],
  );

  const handleUploadMonthly = useCallback(
    async (incoming: MonthlyFileInput[], guardToken?: string) => {
      if (incoming.length === 0) return;
      if (!isGuardTokenValid(guardToken)) return;

      const oversized = incoming.find((f) => getBufferByteLength(f.buffer) > MAX_OFFICE_FILE_BYTES);
      if (oversized) {
        setErrorMessage(`文件「${oversized.filename}」超过 20 MB 大小上限，请检查后重新选择。`);
        return;
      }

      userMutationSeqRef.current += 1;
      setErrorMessage(null);
      pendingUploadCountRef.current += 1;
      setIsProcessing(true);
      const reqEpoch = workspaceEpochRef.current;

      const runQueuedUpload = async (): Promise<void> => {
        try {
          if (workspaceEpochRef.current !== reqEpoch || !isGuardTokenValid(guardToken)) return;

          const ctx = liveUploadContextRef.current;
          const activeSnapshot = ctx.activeSnapshot;
          if (activeSnapshot?.isFrozen) {
            setErrorMessage('当前工作区月报源文件已冻结，不可再上传或修改。');
            return;
          }

          const savedMapSnapshot: Record<string, SavedPartitionWorkspace> = {
            ...ctx.partitionsByKey,
            ...(activeSnapshot ? { [activeSnapshot.key]: activeSnapshot } : {}),
          };

          // 1. Pre-parse SHA-256 raw byte Hash deduplication against existing uploads & in-batch duplicates
          const existingHashToLabel = new Map<string, string>();
          const collectHashesFromWorkspace = (ws: SavedPartitionWorkspace | null | undefined) => {
            if (!ws) return;
            const reps = ws.bundle?.reports ?? ws.seedReports ?? [];
            for (const rep of reps) {
              const label = getDisplayNameForReport(rep, ws.employeeName);
              const hash =
                rep.fileHash && rep.fileHash.trim().length > 0
                  ? rep.fileHash.trim()
                  : ws.filesByMonth[rep.month]
                    ? computeFileBufferHash(ws.filesByMonth[rep.month].buffer)
                    : '';
              if (hash && !existingHashToLabel.has(hash)) {
                existingHashToLabel.set(hash, label);
              }
            }
            for (const [mStr, f] of Object.entries(ws.filesByMonth ?? {})) {
              if (!f?.buffer) continue;
              const hash = computeFileBufferHash(f.buffer);
              if (!existingHashToLabel.has(hash)) {
                existingHashToLabel.set(
                  hash,
                  formatNormalizedReportDisplayName(
                    ws.employeeName || ws.meta.employeeName,
                    Number(mStr),
                  ),
                );
              }
            }
          };

          collectHashesFromWorkspace(activeSnapshot);
          for (const ws of Object.values(savedMapSnapshot)) {
            if (ws !== activeSnapshot) collectHashesFromWorkspace(ws);
          }

          const nonDuplicateIncoming: Array<{ file: MonthlyFileInput; hash: string }> = [];
          const existingDuplicates: DuplicateFileNotice[] = [];
          const inBatchDuplicates: Array<{ incomingFilename: string; matchedHash: string }> = [];
          const seenBatchHashes = new Set<string>();

          for (const file of incoming) {
            const hash = computeFileBufferHash(file.buffer);
            const matchedExisting = existingHashToLabel.get(hash);
            if (matchedExisting) {
              existingDuplicates.push({
                incomingLabel: stripSpreadsheetExt(file.filename),
                matchedDisplayName: matchedExisting,
              });
              continue;
            }
            if (seenBatchHashes.has(hash)) {
              inBatchDuplicates.push({
                incomingFilename: file.filename,
                matchedHash: hash,
              });
              continue;
            }
            seenBatchHashes.add(hash);
            nonDuplicateIncoming.push({ file, hash });
          }

          if (nonDuplicateIncoming.length === 0) {
            if (
              existingDuplicates.length > 0 &&
              workspaceEpochRef.current === reqEpoch &&
              isGuardTokenValid(guardToken)
            ) {
              setDuplicateFileNotices(existingDuplicates);
            }
            return;
          }

          // 2. Parse only non-duplicate incoming workbooks
          const reportToFile = new Map<MonthlyReportParsed, MonthlyFileInput>();
          const actualItemsToFile = new Map<RawWorkItem[], MonthlyFileInput>();

          const registerPair = (report: MonthlyReportParsed, file?: MonthlyFileInput) => {
            if (!file) return;
            reportToFile.set(report, file);
            actualItemsToFile.set(report.actualItems, file);
          };

          const parsedIncomingEntries: Array<{
            report: MonthlyReportParsed;
            file: MonthlyFileInput;
            hash: string;
          }> = [];
          const parsedHashToLabel = new Map<string, string>();
          try {
            for (const { file, hash } of nonDuplicateIncoming) {
              const parsed = await parseMonthlyWorkbook(file);
              registerPair(parsed, file);
              parsedIncomingEntries.push({ report: parsed, file, hash });
              parsedHashToLabel.set(hash, getDisplayNameForReport(parsed, ctx.meta.employeeName));
            }
          } catch (err) {
            if (workspaceEpochRef.current === reqEpoch && isGuardTokenValid(guardToken)) {
              setErrorMessage(
                err instanceof Error ? err.message : '月度考评表解析失败，请检查文件格式',
              );
            }
            return;
          }

          if (workspaceEpochRef.current !== reqEpoch || !isGuardTokenValid(guardToken)) return;

          const allDuplicateNotices: DuplicateFileNotice[] = [
            ...existingDuplicates,
            ...inBatchDuplicates.map((d) => ({
              incomingLabel: stripSpreadsheetExt(d.incomingFilename),
              matchedDisplayName: parsedHashToLabel.get(d.matchedHash) ?? '本次已导入月报',
            })),
          ];

          // 3. Detect different-hash same-month conflicts (queue confirmation modal) and frozen target guards
          const existingActiveReports = ctx.bundle?.reports ?? ctx.seedReports;
          const existingHasCommittedYear =
            activeSnapshot !== null &&
            (ctx.yearLocked ||
              activeSnapshot.yearLocked ||
              existingActiveReports.some((r) => hasExplicitReportYear(r)));

          const batchExplicitYears = new Set<number>();
          for (const entry of parsedIncomingEntries) {
            if (hasExplicitReportYear(entry.report) && entry.report.yearHint > 0) {
              batchExplicitYears.add(entry.report.yearHint);
            }
          }
          const fallbackEmpForIncoming = !isPlaceholderEmployeeName(activeSnapshot?.employeeName)
            ? activeSnapshot!.employeeName
            : ctx.meta.employeeName;
          const fallbackYearForIncoming = ctx.yearLocked
            ? ctx.meta.year
            : existingHasCommittedYear && activeSnapshot
              ? activeSnapshot.year
              : batchExplicitYears.size === 1
                ? Array.from(batchExplicitYears)[0]
                : undefined;

          const isPlaceholderOnlyActive =
            Object.keys(savedMapSnapshot).length === 1 &&
            activeSnapshot !== null &&
            isPlaceholderEmployeeName(activeSnapshot.employeeName);

          const nonConflictingEntries: Array<{
            report: MonthlyReportParsed;
            file: MonthlyFileInput;
          }> = [];
          const queuedReplacements: PendingMonthReplacement[] = [];
          const seenFreshMonthKeys = new Map<string, string>();
          let frozenTargetBlocked = false;

          for (let idx = 0; idx < parsedIncomingEntries.length; idx += 1) {
            const entry = parsedIncomingEntries[idx];
            const singlePart = partitionReportsByEmployeeYear([entry.report], {
              fallbackEmployeeName: fallbackEmpForIncoming,
              fallbackYear: fallbackYearForIncoming,
            })[0];
            const resolvedKey =
              singlePart?.key ??
              `${fallbackEmpForIncoming || '未填姓名'}::${fallbackYearForIncoming || DEFAULT_YEAR}`;
            const resolvedEmp = singlePart?.employeeName ?? fallbackEmpForIncoming;
            const resolvedYear = singlePart?.year ?? entry.report.yearHint;

            let existingTargetWs: SavedPartitionWorkspace | null =
              savedMapSnapshot[resolvedKey] ??
              (isPlaceholderOnlyActive && activeSnapshot && activeSnapshot.year === resolvedYear
                ? activeSnapshot
                : null);

            if (
              !existingTargetWs &&
              activeSnapshot &&
              !activeSnapshot.isFrozen &&
              !existingHasCommittedYear &&
              (isPlaceholderOnlyActive ||
                normalizeEmp(activeSnapshot.employeeName) === normalizeEmp(resolvedEmp) ||
                (isPlaceholderEmployeeName(activeSnapshot.employeeName) &&
                  isPlaceholderEmployeeName(resolvedEmp)))
            ) {
              existingTargetWs = activeSnapshot;
            }

            if (existingTargetWs?.isFrozen) {
              frozenTargetBlocked = true;
              continue;
            }

            const existingMonthReport = existingTargetWs
              ? (existingTargetWs.bundle?.reports ?? existingTargetWs.seedReports ?? []).find(
                  (r) => r.month === entry.report.month,
                )
              : undefined;

            const freshKey = `${existingTargetWs?.key ?? resolvedKey}::${entry.report.month}`;
            const existingInBatchLabel = seenFreshMonthKeys.get(freshKey);

            if (existingMonthReport && existingTargetWs) {
              queuedReplacements.push({
                id: `rep-${existingTargetWs.key}-${entry.report.month}-${Date.now()}-${idx}`,
                partitionKey: existingTargetWs.key,
                month: entry.report.month,
                existingDisplayName: getDisplayNameForReport(
                  existingMonthReport,
                  existingTargetWs.employeeName,
                ),
                incomingDisplayName: getDisplayNameForReport(
                  entry.report,
                  existingTargetWs.employeeName,
                ),
                incomingFile: entry.file,
                incomingReport: entry.report,
                guardToken,
              });
            } else if (existingInBatchLabel) {
              queuedReplacements.push({
                id: `rep-batch-${resolvedKey}-${entry.report.month}-${Date.now()}-${idx}`,
                partitionKey: resolvedKey,
                month: entry.report.month,
                existingDisplayName: existingInBatchLabel,
                incomingDisplayName: getDisplayNameForReport(
                  entry.report,
                  singlePart?.employeeName,
                ),
                incomingFile: entry.file,
                incomingReport: entry.report,
                guardToken,
              });
            } else {
              seenFreshMonthKeys.set(
                freshKey,
                getDisplayNameForReport(entry.report, singlePart?.employeeName),
              );
              nonConflictingEntries.push({ report: entry.report, file: entry.file });
            }
          }

          const flushBatchModals = () => {
            if (allDuplicateNotices.length > 0) {
              setDuplicateFileNotices(allDuplicateNotices);
            }
            if (queuedReplacements.length > 0) {
              setPendingMonthReplacements((prev) => [...prev, ...queuedReplacements]);
            }
          };

          if (frozenTargetBlocked) {
            setErrorMessage('目标工作区月报源文件已冻结，不可再上传或覆盖。');
          }

          if (nonConflictingEntries.length === 0) {
            flushBatchModals();
            return;
          }

          // 4. Merge all non-conflicting incoming files into their isolated (employee x year) partitions
          const pairedEntries: Array<{ report: MonthlyReportParsed; file?: MonthlyFileInput }> = [
            ...existingActiveReports.map((rep) => ({
              report: rep,
              file: ctx.filesByMonth[rep.month],
            })),
            ...nonConflictingEntries.map((entry) => ({
              report: entry.report,
              file: entry.file,
            })),
          ];

          const entryFileByReport = new Map<MonthlyReportParsed, MonthlyFileInput | undefined>(
            pairedEntries.map((entry) => [entry.report, entry.file]),
          );
          const { uniqueReports: combined } = deduplicateReportsByFileHash(
            pairedEntries.map((entry) => entry.report),
          );
          combined.forEach((rep) => {
            registerPair(rep, entryFileByReport.get(rep));
          });

          const pinnedYears = new Map<MonthlyReportParsed, number>();
          const pinnedEmployees = new Map<MonthlyReportParsed, string>();

          const existingReportSet = new Set(existingActiveReports);
          if (existingHasCommittedYear && activeSnapshot) {
            for (const rep of combined) {
              if (!existingReportSet.has(rep)) continue;
              pinnedYears.set(rep, activeSnapshot.year);
              if (!isPlaceholderEmployeeName(activeSnapshot.employeeName)) {
                pinnedEmployees.set(rep, activeSnapshot.employeeName);
              }
            }
          }

          const partitions = partitionReportsByEmployeeYear(combined, {
            fallbackEmployeeName: ctx.meta.employeeName,
            fallbackYear: ctx.yearLocked
              ? ctx.meta.year
              : existingHasCommittedYear && activeSnapshot
                ? activeSnapshot.year
                : fallbackYearForIncoming,
            pinnedYears,
            pinnedEmployees,
          });

          if (partitions.length === 0) {
            return;
          }

          const lastIncoming = nonConflictingEntries[nonConflictingEntries.length - 1].report;
          const targetPartition =
            partitions.find((p) =>
              p.reports.some(
                (r) => r === lastIncoming || r.actualItems === lastIncoming.actualItems,
              ),
            ) ?? partitions[partitions.length - 1];

          const isSingleWorkspaceContinuation =
            partitions.length === 1 && Object.keys(savedMapSnapshot).length <= 1;

          const nextPartitionsMap: Record<string, SavedPartitionWorkspace> = {
            ...savedMapSnapshot,
          };

          if (
            isSingleWorkspaceContinuation &&
            ctx.activePartitionKey &&
            ctx.activePartitionKey !== partitions[0].key
          ) {
            delete nextPartitionsMap[ctx.activePartitionKey];
          }

          let priorConflictNotice: string | null = null;

          for (const part of partitions) {
            const prevSaved = savedMapSnapshot[part.key];
            if (prevSaved?.isFrozen) {
              continue;
            }

            let mergedPartReports = part.reports;
            if (prevSaved && part.key !== ctx.activePartitionKey) {
              const prevReports = prevSaved.bundle?.reports ?? prevSaved.seedReports;
              for (const prevRep of prevReports) {
                registerPair(prevRep, prevSaved.filesByMonth[prevRep.month]);
              }
              const byMonth = new Map<number, MonthlyReportParsed>();
              for (const r of prevReports) byMonth.set(r.month, r);
              for (const r of part.reports) byMonth.set(r.month, r);
              mergedPartReports = Array.from(byMonth.values()).sort((a, b) => a.month - b.month);
            }

            const partSeedReports: MonthlyReportParsed[] = [];
            const partMonthlyFiles: MonthlyFileInput[] = [];
            const partFilesByMonth: Record<number, MonthlyFileInput> = {};

            for (const rep of mergedPartReports) {
              const matchedFile =
                reportToFile.get(rep) ?? actualItemsToFile.get(rep.actualItems);
              if (matchedFile) {
                partFilesByMonth[rep.month] = matchedFile;
                partMonthlyFiles.push(matchedFile);
              } else {
                partSeedReports.push(rep);
              }
            }

            const inheritActiveState =
              isSingleWorkspaceContinuation ||
              (activeSnapshot !== null && part.key === activeSnapshot.key);
            const baseWs = inheritActiveState ? activeSnapshot : prevSaved ?? null;

            const candidatePriorFileName = inheritActiveState
              ? ctx.priorFileName
              : (baseWs?.priorFileName ?? null);
            const candidatePriorBuf = inheritActiveState
              ? ctx.priorBuffer
              : (baseWs?.priorBuffer ?? null);
            let candidatePriorBaseline = inheritActiveState
              ? ctx.priorBaseline
              : (baseWs?.priorBaseline ?? null);

            if (!candidatePriorBaseline && candidatePriorBuf) {
              try {
                candidatePriorBaseline = await parsePriorAnnualDocx(candidatePriorBuf);
              } catch {
                candidatePriorBaseline = null;
              }
            }

            const priorRealEmp = !isPlaceholderEmployeeName(candidatePriorBaseline?.employeeName)
              ? candidatePriorBaseline!.employeeName.trim()
              : '';
            const partRealEmp = !isPlaceholderEmployeeName(part.employeeName)
              ? part.employeeName.trim()
              : '';
            const hasPriorEmployeeConflict =
              Boolean(priorRealEmp) && Boolean(partRealEmp) && priorRealEmp !== partRealEmp;

            if (hasPriorEmployeeConflict) {
              priorConflictNotice = `检测到上年度考核表（${priorRealEmp}）与导入月报人员（${partRealEmp}）不一致，已自动隔离上年基线。`;
            }

            const baseMeta: UserMetaSupplement = baseWs
              ? {
                  ...baseWs.meta,
                  year: part.year,
                  employeeName: !isPlaceholderEmployeeName(baseWs.meta.employeeName)
                    ? baseWs.meta.employeeName
                    : !isPlaceholderEmployeeName(part.employeeName)
                      ? part.employeeName
                      : '',
                }
              : {
                  ...createDefaultMeta(part.year),
                  employeeName: !isPlaceholderEmployeeName(part.employeeName)
                    ? part.employeeName
                    : !isPlaceholderEmployeeName(ctx.meta.employeeName) &&
                        isSingleWorkspaceContinuation
                      ? ctx.meta.employeeName
                      : '',
                  department: ctx.meta.department || '传感与仪器中心',
                  jobTitle: ctx.meta.jobTitle || '工程师',
                };

            const builtWs = await buildWorkspaceFromInputs({
              key: part.key,
              partitionEmployeeName: part.employeeName,
              partitionYear: part.year,
              isFrozen: false,
              nextSeedReports: partSeedReports,
              nextMonthlyFiles: partMonthlyFiles,
              nextFilesByMonth: partFilesByMonth,
              nextPriorFileName: hasPriorEmployeeConflict ? null : candidatePriorFileName,
              nextPriorBuf: hasPriorEmployeeConflict ? null : candidatePriorBuf,
              nextPriorBaseline: hasPriorEmployeeConflict ? null : candidatePriorBaseline,
              metaHint: baseMeta,
              nextYearLocked: inheritActiveState ? ctx.yearLocked : baseWs?.yearLocked ?? false,
              existingSelections: inheritActiveState
                ? ctx.selectedOptions
                : baseWs?.selectedOptions ?? {},
              existingConfirmedArbitrations: inheritActiveState
                ? ctx.confirmedArbitrations
                : baseWs?.confirmedArbitrations ?? {},
              manualPatches: inheritActiveState
                ? ctx.userDisambigPatches
                : baseWs?.userDisambigPatches ?? [],
              activeLlmDisPatch: inheritActiveState
                ? ctx.llmDisambigPatch
                : baseWs?.llmDisambigPatch ?? null,
              activeLlmSynPatch: inheritActiveState
                ? ctx.llmSynthPatch
                : baseWs?.llmSynthPatch ?? null,
              activeDocOverrides: inheritActiveState
                ? ctx.docFieldOverrides
                : baseWs?.docFieldOverrides ?? {},
              activeSegOverrides: inheritActiveState
                ? ctx.segmentOverrides
                : baseWs?.segmentOverrides ?? {},
              activeDrafts: inheritActiveState
                ? activeDraftsByMonthRef.current
                : baseWs?.draftsByMonth ?? {},
            });

            nextPartitionsMap[part.key] = builtWs;
          }

          if (workspaceEpochRef.current !== reqEpoch || !isGuardTokenValid(guardToken)) return;

          if (
            ctx.activePartitionKey &&
            !partitions.some((p) => p.key === ctx.activePartitionKey) &&
            !savedMapSnapshot[ctx.activePartitionKey]?.ledger
          ) {
            delete nextPartitionsMap[ctx.activePartitionKey];
          }

          const nextActiveWs = nextPartitionsMap[targetPartition.key];
          if (!nextActiveWs) {
            flushBatchModals();
            return;
          }

          liveUploadContextRef.current = {
            ...liveUploadContextRef.current,
            partitionsByKey: nextPartitionsMap,
          };
          setPartitionsByKey(nextPartitionsMap);
          applyPartitionToActiveState(nextActiveWs);
          flushBatchModals();

          const totalPartitionsCount = Object.keys(nextPartitionsMap).length;
          const splitOccurred =
            partitions.length > 1 ||
            (totalPartitionsCount > 1 &&
              ctx.activePartitionKey !== null &&
              targetPartition.key !== ctx.activePartitionKey);

          if (priorConflictNotice) {
            setToastMessage(priorConflictNotice);
          } else if (splitOccurred) {
            setToastMessage('检测到不同人员或年度的月报，已按姓名与年度自动分仓隔离。');
          }
        } catch (err) {
          if (workspaceEpochRef.current === reqEpoch && isGuardTokenValid(guardToken)) {
            setErrorMessage(
              err instanceof Error ? err.message : '月度考评表解析失败，请检查文件格式',
            );
          }
        } finally {
          if (workspaceEpochRef.current === reqEpoch) {
            pendingUploadCountRef.current = Math.max(0, pendingUploadCountRef.current - 1);
            if (pendingUploadCountRef.current === 0) {
              setIsProcessing(false);
            }
          }
        }
      };

      const nextChain = uploadQueueRef.current.then(runQueuedUpload, runQueuedUpload);
      uploadQueueRef.current = nextChain;
      await nextChain;
    },
    [isGuardTokenValid, buildWorkspaceFromInputs, applyPartitionToActiveState],
  );

  const handleCancelMonthReplacement = useCallback(() => {
    setPendingMonthReplacements((prev) => prev.slice(1));
  }, []);

  const handleConfirmMonthReplacement = useCallback(async () => {
    const item = pendingMonthReplacements[0];
    if (!item) return;
    setPendingMonthReplacements((prev) => prev.slice(1));
    if (!isGuardTokenValid(item.guardToken)) return;

    userMutationSeqRef.current += 1;
    setErrorMessage(null);
    pendingUploadCountRef.current += 1;
    setIsProcessing(true);
    const reqEpoch = workspaceEpochRef.current;

    const runQueuedReplace = async (): Promise<void> => {
      try {
        if (workspaceEpochRef.current !== reqEpoch || !isGuardTokenValid(item.guardToken)) return;

        const ctx = liveUploadContextRef.current;
        const activeSnapshot = ctx.activeSnapshot;
        const savedMapSnapshot: Record<string, SavedPartitionWorkspace> = {
          ...ctx.partitionsByKey,
          ...(activeSnapshot ? { [activeSnapshot.key]: activeSnapshot } : {}),
        };

        const targetWs = savedMapSnapshot[item.partitionKey] ?? activeSnapshot;
        if (!targetWs) return;
        if (targetWs.isFrozen) {
          setErrorMessage('目标工作区月报源文件已冻结，不可再替换或修改。');
          return;
        }

        const nextSeedReports = targetWs.seedReports.filter((r) => r.month !== item.month);
        const nextFilesByMonth: Record<number, MonthlyFileInput> = {
          ...targetWs.filesByMonth,
          [item.month]: item.incomingFile,
        };
        const existingReps = targetWs.bundle?.reports ?? targetWs.seedReports ?? [];
        const remainingReports = existingReps.filter((r) => r.month !== item.month);
        for (const rep of remainingReports) {
          if (!nextFilesByMonth[rep.month] && !nextSeedReports.some((s) => s.month === rep.month)) {
            nextSeedReports.push(rep);
          }
        }

        const sortedMonths = Object.keys(nextFilesByMonth)
          .map((m) => Number(m))
          .sort((a, b) => a - b);
        const nextMonthlyFiles = sortedMonths.map((m) => nextFilesByMonth[m]);

        const resolvedEmpName = !isPlaceholderEmployeeName(item.incomingReport.employeeName)
          ? item.incomingReport.employeeName
          : targetWs.employeeName;

        const remainingHasCommittedYear =
          targetWs.yearLocked || remainingReports.some((r) => hasExplicitReportYear(r));
        const nextYear =
          !remainingHasCommittedYear &&
          hasExplicitReportYear(item.incomingReport) &&
          item.incomingReport.yearHint > 0
            ? item.incomingReport.yearHint
            : targetWs.year;

        const builtWs = await buildWorkspaceFromInputs({
          key: targetWs.key,
          partitionEmployeeName: resolvedEmpName,
          partitionYear: nextYear,
          isFrozen: false,
          nextSeedReports,
          nextMonthlyFiles,
          nextFilesByMonth,
          nextPriorFileName: targetWs.priorFileName,
          nextPriorBuf: targetWs.priorBuffer,
          nextPriorBaseline: targetWs.priorBaseline,
          metaHint: {
            ...targetWs.meta,
            year: nextYear,
            employeeName: !isPlaceholderEmployeeName(targetWs.meta.employeeName)
              ? targetWs.meta.employeeName
              : !isPlaceholderEmployeeName(resolvedEmpName)
                ? resolvedEmpName
                : '',
          },
          nextYearLocked: targetWs.yearLocked,
          existingSelections: targetWs.selectedOptions,
          existingConfirmedArbitrations: targetWs.confirmedArbitrations,
          manualPatches: targetWs.userDisambigPatches,
          activeLlmDisPatch: targetWs.llmDisambigPatch,
          activeLlmSynPatch: targetWs.llmSynthPatch,
          activeDocOverrides: targetWs.docFieldOverrides,
          activeSegOverrides: targetWs.segmentOverrides,
          activeDrafts: targetWs.draftsByMonth,
        });

        if (workspaceEpochRef.current !== reqEpoch || !isGuardTokenValid(item.guardToken)) return;

        const finalEmpKeyName = !isPlaceholderEmployeeName(builtWs.bundle?.employeeName)
          ? builtWs.bundle!.employeeName
          : !isPlaceholderEmployeeName(builtWs.meta.employeeName)
            ? builtWs.meta.employeeName
            : '未填姓名';
        const finalYear =
          builtWs.bundle?.year || builtWs.meta.year || nextYear || DEFAULT_YEAR;
        const canonicalKey = `${finalEmpKeyName}::${finalYear}`;

        const collidingWs =
          targetWs.key !== canonicalKey ? savedMapSnapshot[canonicalKey] : undefined;
        if (collidingWs?.isFrozen) {
          setErrorMessage('目标工作区月报源文件已冻结，不可再替换或修改。');
          return;
        }
        const resolvedFinalKey = collidingWs ? targetWs.key : canonicalKey;

        const finalizedWs: SavedPartitionWorkspace = {
          ...builtWs,
          key: resolvedFinalKey,
          label: formatPartitionLabel(builtWs.meta.employeeName, finalYear),
          isFrozen: false,
        };

        const nextPartitionsMap: Record<string, SavedPartitionWorkspace> = {
          ...savedMapSnapshot,
        };
        if (targetWs.key !== resolvedFinalKey) {
          delete nextPartitionsMap[targetWs.key];
        }
        nextPartitionsMap[resolvedFinalKey] = finalizedWs;

        liveUploadContextRef.current = {
          ...liveUploadContextRef.current,
          partitionsByKey: nextPartitionsMap,
        };
        setPartitionsByKey(nextPartitionsMap);
        if (targetWs.key !== resolvedFinalKey) {
          setPendingMonthReplacements((prev) =>
            prev.map((p) =>
              p.partitionKey === targetWs.key ? { ...p, partitionKey: resolvedFinalKey } : p,
            ),
          );
        }
        if (ctx.activePartitionKey === targetWs.key || ctx.activePartitionKey === resolvedFinalKey) {
          applyPartitionToActiveState(finalizedWs);
        }
        setToastMessage(`已替换 ${item.month} 月工作总结（${item.incomingDisplayName}）。`);
      } catch (err) {
        if (workspaceEpochRef.current === reqEpoch && isGuardTokenValid(item.guardToken)) {
          setErrorMessage(
            err instanceof Error ? err.message : '替换月度考评表失败，请检查文件格式',
          );
        }
      } finally {
        if (workspaceEpochRef.current === reqEpoch) {
          pendingUploadCountRef.current = Math.max(0, pendingUploadCountRef.current - 1);
          if (pendingUploadCountRef.current === 0) {
            setIsProcessing(false);
          }
        }
      }
    };

    const nextChain = uploadQueueRef.current.then(runQueuedReplace, runQueuedReplace);
    uploadQueueRef.current = nextChain;
    await nextChain;
  }, [
    pendingMonthReplacements,
    isGuardTokenValid,
    buildWorkspaceFromInputs,
    applyPartitionToActiveState,
  ]);

  const handleSelectPartition = useCallback(
    (nextKey: string) => {
      if (!nextKey || nextKey === activePartitionKey) return;
      const target = partitionsByKey[nextKey];
      if (!target) return;

      userMutationSeqRef.current += 1;
      const currentSnap = snapshotCurrentActiveWorkspace();
      if (currentSnap) {
        setPartitionsByKey((prev) => ({
          ...prev,
          [currentSnap.key]: currentSnap,
        }));
      }

      workspaceEpochRef.current += 1;
      pendingUploadCountRef.current = 0;
      setIsProcessing(false);
      setLlmStatus((prev) => (prev === 'running' ? 'ready' : prev));
      setErrorMessage(null);
      setInvalidBatchFilenames([]);
      setDuplicateFileNotices([]);
      setPendingMonthReplacements([]);
      applyPartitionToActiveState(target);
      setDataCheckOpen(
        target.isFrozen &&
          countPendingArbitrations(target.ledger, target.confirmedArbitrations) > 0,
      );
      setToastMessage(`已切换至「${target.label}」独立工作区。`);
    },
    [
      activePartitionKey,
      partitionsByKey,
      snapshotCurrentActiveWorkspace,
      applyPartitionToActiveState,
    ],
  );

  const handleRemoveMonthByNumber = useCallback(
    async (targetMonth: number) => {
      if (isActiveFrozen || liveUploadContextRef.current.activeSnapshot?.isFrozen) return;
      const nextSeedReports = seedReports.filter((r) => r.month !== targetMonth);
      const nextFilesByMonth = { ...filesByMonth };
      delete nextFilesByMonth[targetMonth];

      const sortedMonths = Object.keys(nextFilesByMonth)
        .map((m) => Number(m))
        .sort((a, b) => a - b);
      const nextMonthlyFiles = sortedMonths.map((m) => nextFilesByMonth[m]);
      const hasRemaining = nextMonthlyFiles.length > 0 || nextSeedReports.length > 0;

      const ok = await ingestAndBuild({
        nextSeedReports,
        nextMonthlyFiles,
        nextFilesByMonth,
        nextPriorFileName: priorFileName,
        nextPriorBuf: priorBuffer,
        nextPriorBaseline: priorBaseline,
        metaHint: meta,
        nextYearLocked: yearLocked,
        preservePartitionYear: true,
      });
      if (ok) {
        setToastMessage(
          hasRemaining ? `已移除 ${targetMonth} 月考评表并更新汇总。` : '已移除全部月报文件。',
        );
      }
    },
    [
      isActiveFrozen,
      seedReports,
      filesByMonth,
      ingestAndBuild,
      priorFileName,
      priorBuffer,
      priorBaseline,
      meta,
      yearLocked,
    ],
  );

  const handleRemoveMonthlyFile = useCallback(
    async (index: number) => {
      if (isActiveFrozen || liveUploadContextRef.current.activeSnapshot?.isFrozen) return;
      let nextSeedReports = [...seedReports];
      const nextFilesByMonth = { ...filesByMonth };

      if (bundle && bundle.reports.length > 0) {
        const targetReport = bundle.reports[index];
        if (!targetReport) return;
        const targetMonth = targetReport.month;
        nextSeedReports = nextSeedReports.filter((r) => r.month !== targetMonth);
        delete nextFilesByMonth[targetMonth];
      } else {
        const nextList = monthlyFiles.filter((_, idx) => idx !== index);
        const ok = await ingestAndBuild({
          nextSeedReports: [],
          nextMonthlyFiles: nextList,
          nextFilesByMonth: {},
          nextPriorFileName: priorFileName,
          nextPriorBuf: priorBuffer,
          nextPriorBaseline: priorBaseline,
          metaHint: meta,
          nextYearLocked: yearLocked,
          preservePartitionYear: true,
        });
        if (ok) {
          setToastMessage(
            nextList.length > 0 ? '已移除该月报文件并重算年度汇总。' : '已移除全部月报文件。',
          );
        }
        return;
      }

      const sortedMonths = Object.keys(nextFilesByMonth)
        .map((m) => Number(m))
        .sort((a, b) => a - b);
      const nextMonthlyFiles = sortedMonths.map((m) => nextFilesByMonth[m]);
      const hasRemaining = nextMonthlyFiles.length > 0 || nextSeedReports.length > 0;

      const ok = await ingestAndBuild({
        nextSeedReports,
        nextMonthlyFiles,
        nextFilesByMonth,
        nextPriorFileName: priorFileName,
        nextPriorBuf: priorBuffer,
        nextPriorBaseline: priorBaseline,
        metaHint: meta,
        nextYearLocked: yearLocked,
        preservePartitionYear: true,
      });
      if (ok) {
        setToastMessage(
          hasRemaining ? '已移除该月报文件并重算年度汇总。' : '已移除全部月报文件。',
        );
      }
    },
    [
      isActiveFrozen,
      seedReports,
      filesByMonth,
      bundle,
      monthlyFiles,
      ingestAndBuild,
      priorFileName,
      priorBuffer,
      priorBaseline,
      meta,
      yearLocked,
    ],
  );

  const handleLoadDemoSample = useCallback(async () => {
    userMutationSeqRef.current += 1;
    clearWorkspaceStateInternal();
    const reqEpoch = workspaceEpochRef.current;
    setIsProcessing(true);

    try {
      const demoFiles = await loadBuiltinDemoMonthlyFiles();
      if (workspaceEpochRef.current !== reqEpoch) return;

      const demoFilesByMonth: Record<number, MonthlyFileInput> = {};
      for (const file of demoFiles) {
        const parsed = await parseMonthlyWorkbook(file);
        demoFilesByMonth[parsed.month] = file;
      }
      if (workspaceEpochRef.current !== reqEpoch) return;

      const sortedMonths = Object.keys(demoFilesByMonth)
        .map((m) => Number(m))
        .sort((a, b) => a - b);
      const orderedDemoFiles = sortedMonths.map((m) => demoFilesByMonth[m]);

      const ok = await ingestAndBuild({
        nextSeedReports: [],
        nextMonthlyFiles: orderedDemoFiles,
        nextFilesByMonth: demoFilesByMonth,
        nextPriorFileName: null,
        nextPriorBuf: null,
        nextPriorBaseline: null,
        metaHint: createDefaultMeta(DEFAULT_YEAR),
        nextYearLocked: false,
        patchesOverride: [],
        cleanContext: true,
      });
      if (ok && workspaceEpochRef.current === reqEpoch) {
        hasEnteredWorkbenchRef.current = true;
        setHasEnteredWorkbench(true);
        setHasVisitedWorkbench(true);
        setIsActiveFrozen(true);
        setPartitionsByKey((prev) => {
          const next: Record<string, SavedPartitionWorkspace> = {};
          for (const [k, ws] of Object.entries(prev)) {
            next[k] = { ...ws, isFrozen: true };
          }
          return next;
        });
        setCanvasView('word');
        setToastMessage('已载入 1–10 月示例数据，可直接审阅或导出。');
      }
    } catch (err) {
      if (workspaceEpochRef.current === reqEpoch) {
        setErrorMessage(err instanceof Error ? err.message : '载入示例数据失败');
        setIsProcessing(false);
      }
    }
  }, [clearWorkspaceStateInternal, ingestAndBuild]);

  const handleUploadPriorDocx = useCallback(
    async (name: string, buf: Uint8Array, guardToken?: string) => {
      if (!isGuardTokenValid(guardToken)) return;
      if (buf.byteLength > MAX_OFFICE_FILE_BYTES) {
        setErrorMessage(`文件「${name}」超过 20 MB 大小上限，请检查后重新选择。`);
        return;
      }

      let parsedPrior: PriorDocxBaseline;
      try {
        parsedPrior = await parsePriorAnnualDocx(buf);
      } catch (err) {
        if (isGuardTokenValid(guardToken)) {
          setErrorMessage(
            err instanceof Error
              ? `上年度考核表解析失败：${err.message}`
              : '上年度考核表解析失败，请检查 .docx 文件格式',
          );
        }
        return;
      }

      if (!isGuardTokenValid(guardToken)) return;

      userMutationSeqRef.current += 1;
      setErrorMessage(null);

      if (monthlyFiles.length === 0 && seedReports.length === 0) {
        setPriorFileName(name);
        setPriorBuffer(buf);
        setPriorBaseline(parsedPrior);
        setToastMessage(`已附带上年度考核表《${name}》，请继续导入本年度月报。`);
        return;
      }

      const activeRealEmp = !isPlaceholderEmployeeName(meta.employeeName)
        ? meta.employeeName.trim()
        : !isPlaceholderEmployeeName(bundle?.employeeName)
          ? bundle!.employeeName.trim()
          : '';
      const priorRealEmp = !isPlaceholderEmployeeName(parsedPrior.employeeName)
        ? parsedPrior.employeeName.trim()
        : '';

      if (activeRealEmp && priorRealEmp && activeRealEmp !== priorRealEmp) {
        setErrorMessage(
          `上年度考核表姓名为「${priorRealEmp}」，与当前工作区人员「${activeRealEmp}」不一致，已拒绝混入。`,
        );
        return;
      }

      setPriorFileName(name);
      setPriorBuffer(buf);
      setPriorBaseline(parsedPrior);

      const ok = await ingestAndBuild({
        nextSeedReports: seedReports,
        nextMonthlyFiles: monthlyFiles,
        nextFilesByMonth: filesByMonth,
        nextPriorFileName: name,
        nextPriorBuf: buf,
        nextPriorBaseline: parsedPrior,
        metaHint: meta,
        nextYearLocked: yearLocked,
        preservePartitionYear: true,
      });
      if (ok) {
        setToastMessage(`已应用上年度考核表《${name}》基线信息。`);
      }
    },
    [
      isGuardTokenValid,
      monthlyFiles,
      seedReports,
      filesByMonth,
      meta,
      bundle,
      yearLocked,
      ingestAndBuild,
    ],
  );

  const handleChangeMeta = useCallback(
    (nextMeta: UserMetaSupplement, guardToken?: string) => {
      if (!isGuardTokenValid(guardToken)) return;
      userMutationSeqRef.current += 1;
      if (nextMeta.year !== meta.year) {
        setYearLocked(true);
      }

      const nextDocOverrides: Partial<Record<EditableDocField, string>> = {
        ...docFieldOverrides,
      };
      if (nextMeta.annualGoalsOverviewOverride !== meta.annualGoalsOverviewOverride) {
        if (nextMeta.annualGoalsOverviewOverride?.trim()) {
          nextDocOverrides.goalsOverview = nextMeta.annualGoalsOverviewOverride;
        } else {
          delete nextDocOverrides.goalsOverview;
        }
      }
      if (nextMeta.selfEvaluationOverride !== meta.selfEvaluationOverride) {
        if (nextMeta.selfEvaluationOverride?.trim()) {
          nextDocOverrides.selfEvaluation = nextMeta.selfEvaluationOverride;
        } else {
          delete nextDocOverrides.selfEvaluation;
        }
      }
      if (nextMeta.effortDirectionsOverride !== meta.effortDirectionsOverride) {
        if (nextMeta.effortDirectionsOverride?.trim()) {
          nextDocOverrides.effortDirections = nextMeta.effortDirectionsOverride;
        } else {
          delete nextDocOverrides.effortDirections;
        }
      }
      if (nextMeta.suggestionsOverride !== meta.suggestionsOverride) {
        if (nextMeta.suggestionsOverride?.trim()) {
          nextDocOverrides.suggestions = nextMeta.suggestionsOverride;
        } else {
          delete nextDocOverrides.suggestions;
        }
      }

      setDocFieldOverrides(nextDocOverrides);
      setMeta(nextMeta);

      if (bundle && disambiguation) {
        const rawNextLedger = recomputeLedgerWithArbitrations({
          bundle,
          disambiguation,
          meta: nextMeta,
          priorBaseline,
          selectedOptions,
          llmSynthesisPatch: llmSynthPatch,
        });
        setLedger(applyUserDocumentOverrides(rawNextLedger, nextDocOverrides, segmentOverrides));
      } else {
        setLedger((prev) => {
          if (!prev) return prev;
          const baseUpdated: CanonicalAnnualLedger = {
            ...prev,
            meta: nextMeta,
            document: {
              ...prev.document,
              coverYear: nextMeta.year,
              employeeName: nextMeta.employeeName,
              department: nextMeta.department,
              jobTitle: nextMeta.jobTitle,
            },
          };
          return applyUserDocumentOverrides(baseUpdated, nextDocOverrides, segmentOverrides);
        });
      }
    },
    [
      isGuardTokenValid,
      meta,
      docFieldOverrides,
      bundle,
      disambiguation,
      priorBaseline,
      selectedOptions,
      llmSynthPatch,
      segmentOverrides,
    ],
  );

  const rebuildFromManualPatches = useCallback(
    (nextPatches: LlmDisambiguationPatch[], notice: string) => {
      if (!bundle || !baseDisambiguation) return;
      userMutationSeqRef.current += 1;
      setUserDisambigPatches(nextPatches);
      const nextDis = applyAllPatches(baseDisambiguation, llmDisambigPatch, nextPatches);
      setDisambiguation(nextDis);
      const rawNextLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation: nextDis,
        meta,
        priorBaseline,
        selectedOptions,
        llmSynthesisPatch: llmSynthPatch,
      });
      setLedger(applyUserDocumentOverrides(rawNextLedger, docFieldOverrides, segmentOverrides));
      setToastMessage(notice);
    },
    [
      bundle,
      baseDisambiguation,
      applyAllPatches,
      llmDisambigPatch,
      meta,
      priorBaseline,
      selectedOptions,
      llmSynthPatch,
      docFieldOverrides,
      segmentOverrides,
    ],
  );

  const getProjectAnchorSpans = useCallback(
    (projId: string): string[] => {
      const fromLedger = ledger?.projects.find((p) => p.projectId === projId)?.allSourceSpanIds;
      if (fromLedger && fromLedger.length > 0) return [...fromLedger];
      const fromDis = disambiguation?.clusters
        .find((c) => c.projectId === projId)
        ?.actualSpans.map((s) => s.spanId);
      return fromDis ? [...fromDis] : [];
    },
    [ledger, disambiguation],
  );

  const handleManualMerge = useCallback(
    (sourceProjectIds: string[], targetCanonicalName: string, primaryCategoryId: ITEICategoryId) => {
      const sourceAnchorSpanIds: Record<string, string[]> = {};
      const combinedSpans = new Set<string>();
      for (const sid of sourceProjectIds) {
        const spans = getProjectAnchorSpans(sid);
        if (spans.length > 0) {
          sourceAnchorSpanIds[sid] = spans;
          for (const s of spans) combinedSpans.add(s);
        }
      }
      const mergeEntry: NonNullable<LlmDisambiguationPatch['merges']>[number] & {
        anchorSpanIds?: string[];
        sourceAnchorSpanIds?: Record<string, string[]>;
      } = {
        sourceProjectIds,
        targetCanonicalName,
        primaryCategoryId,
        rationale: '用户在项目台账中手动确认合并',
        ...(combinedSpans.size > 0 ? { anchorSpanIds: Array.from(combinedSpans) } : {}),
        ...(Object.keys(sourceAnchorSpanIds).length > 0 ? { sourceAnchorSpanIds } : {}),
      };
      rebuildFromManualPatches(
        [...userDisambigPatches, { merges: [mergeEntry] }],
        `已将 ${sourceProjectIds.length} 项项目合并为「${targetCanonicalName}」。`,
      );
    },
    [getProjectAnchorSpans, userDisambigPatches, rebuildFromManualPatches],
  );

  const handleManualRename = useCallback(
    (projectId: string, canonicalName: string, shortCode?: string) => {
      const anchorSpanIds = getProjectAnchorSpans(projectId);
      const previousCanonicalName = ledger?.projects.find(
        (p) => p.projectId === projectId,
      )?.canonicalName;
      const renameEntry: NonNullable<LlmDisambiguationPatch['renames']>[number] & {
        anchorSpanIds?: string[];
        previousCanonicalName?: string;
      } = {
        projectId,
        canonicalName,
        ...(shortCode !== undefined ? { shortCode } : {}),
        ...(anchorSpanIds.length > 0 ? { anchorSpanIds } : {}),
        ...(previousCanonicalName ? { previousCanonicalName } : {}),
      };
      rebuildFromManualPatches(
        [...userDisambigPatches, { renames: [renameEntry] }],
        `已更新项目名称为「${canonicalName}」。`,
      );
    },
    [getProjectAnchorSpans, ledger, userDisambigPatches, rebuildFromManualPatches],
  );

  const handleManualRecategorize = useCallback(
    (projectId: string, newCategoryId: ITEICategoryId) => {
      const target = ledger?.projects.find((p) => p.projectId === projectId);
      if (!target) return;
      const anchorSpanIds = getProjectAnchorSpans(projectId);
      const recatEntry: NonNullable<LlmDisambiguationPatch['merges']>[number] & {
        anchorSpanIds?: string[];
        sourceAnchorSpanIds?: Record<string, string[]>;
        canonicalName?: string;
      } = {
        sourceProjectIds: [projectId],
        targetCanonicalName: target.canonicalName,
        shortCode: target.shortCode,
        primaryCategoryId: newCategoryId,
        rationale: '用户在项目台账中调整所属业务类别',
        canonicalName: target.canonicalName,
        ...(anchorSpanIds.length > 0
          ? {
              anchorSpanIds,
              sourceAnchorSpanIds: { [projectId]: anchorSpanIds },
            }
          : {}),
      };
      rebuildFromManualPatches(
        [...userDisambigPatches, { merges: [recatEntry] }],
        `已将「${target.canonicalName}」调整至新业务类别。`,
      );
    },
    [ledger, getProjectAnchorSpans, userDisambigPatches, rebuildFromManualPatches],
  );

  const handleUndoProjectPatch = useCallback(() => {
    if (userDisambigPatches.length === 0) return;
    rebuildFromManualPatches(userDisambigPatches.slice(0, -1), '已撤销最近一次项目调整。');
  }, [userDisambigPatches, rebuildFromManualPatches]);

  const handleSelectArbitration = useCallback(
    (arbitrationId: string, optionId: string) => {
      if (!bundle || !disambiguation) return;
      userMutationSeqRef.current += 1;
      const nextSelections = { ...selectedOptions, [arbitrationId]: optionId };
      setSelectedOptions(nextSelections);
      const rawNextLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation,
        meta,
        priorBaseline,
        selectedOptions: nextSelections,
        llmSynthesisPatch: llmSynthPatch,
      });
      setLedger(applyUserDocumentOverrides(rawNextLedger, docFieldOverrides, segmentOverrides));
    },
    [
      bundle,
      disambiguation,
      meta,
      priorBaseline,
      selectedOptions,
      llmSynthPatch,
      docFieldOverrides,
      segmentOverrides,
    ],
  );

  const confirmedArbitrationSet = useMemo(() => {
    const set = new Set<string>();
    for (const arb of ledger?.arbitrations ?? []) {
      if (confirmedArbitrations[arb.id] === computeArbitrationEvidenceFingerprint(arb)) {
        set.add(arb.id);
      }
    }
    return set;
  }, [ledger, confirmedArbitrations]);

  const pendingCheckCount = useMemo(
    () => (ledger?.arbitrations ?? []).filter((a) => !confirmedArbitrationSet.has(a.id)).length,
    [ledger, confirmedArbitrationSet],
  );

  const handleConfirmArbitration = useCallback(
    (arbitrationId: string) => {
      const targetArb = (ledger?.arbitrations ?? []).find((a) => a.id === arbitrationId);
      if (!targetArb) return;
      userMutationSeqRef.current += 1;
      const nextMap: Record<string, string> = {
        ...confirmedArbitrations,
        [arbitrationId]: computeArbitrationEvidenceFingerprint(targetArb),
      };
      setConfirmedArbitrations(nextMap);
      const remaining = countPendingArbitrations(ledger, nextMap);
      if (remaining === 0) {
        setDataCheckOpen(false);
        setToastMessage('各项数据均已确认，右侧核对栏已自动收起。');
      } else {
        setToastMessage('已确认并同步更新考核表、台账与述职 PPT。');
      }
    },
    [confirmedArbitrations, ledger],
  );

  const handleAcceptAllRecommended = useCallback(() => {
    if (!bundle || !disambiguation || !ledger) return;
    userMutationSeqRef.current += 1;
    const rec: Record<string, string> = {};
    const nextConfirmed: Record<string, string> = { ...confirmedArbitrations };
    for (const arb of ledger.arbitrations) {
      rec[arb.id] = arb.recommendedOptionId;
      nextConfirmed[arb.id] = computeArbitrationEvidenceFingerprint(arb);
    }
    setSelectedOptions(rec);
    setConfirmedArbitrations(nextConfirmed);
    setDataCheckOpen(false);
    const rawNextLedger = recomputeLedgerWithArbitrations({
      bundle,
      disambiguation,
      meta,
      priorBaseline,
      selectedOptions: rec,
      llmSynthesisPatch: llmSynthPatch,
    });
    setLedger(applyUserDocumentOverrides(rawNextLedger, docFieldOverrides, segmentOverrides));
    setToastMessage(`已采用全部 ${ledger.arbitrations.length} 项推荐方案，右侧核对栏已自动收起。`);
  }, [
    bundle,
    disambiguation,
    ledger,
    confirmedArbitrations,
    meta,
    priorBaseline,
    llmSynthPatch,
    docFieldOverrides,
    segmentOverrides,
  ]);

  const handleExportWorkspaceJson = useCallback(() => {
    if (!ledger) return;
    try {
      const snapshot = JSON.stringify(
        {
          version: 2,
          ledger,
          bundle,
          priorFileName,
          priorBaseline,
          baseDisambiguation,
          disambiguation,
          selectedOptions,
          confirmedArbitrations,
          userDisambigPatches,
          llmDisambigPatch,
          llmSynthPatch,
          docFieldOverrides,
          segmentOverrides,
          draftsByMonth: activeDraftsByMonthRef.current,
        },
        snapshotJsonReplacer,
      );
      const bytes = new TextEncoder().encode(snapshot);
      if (bytes.byteLength > MAX_SNAPSHOT_JSON_BYTES) {
        setErrorMessage('快照体积超过 50 MB 大小上限，请适当压缩或精简附图后再保存快照。');
        return;
      }
      triggerBrowserDownload(
        bytes,
        `${ledger.meta.employeeName || '年度总结'}_${ledger.meta.year}_工作台快照.json`,
        'application/json',
      );
      setToastMessage('已保存工作台快照，可在任意浏览器恢复审阅进度。');
    } catch (err) {
      setErrorMessage(err instanceof Error ? `保存工作台快照失败：${err.message}` : '保存工作台快照失败');
    }
  }, [
    ledger,
    bundle,
    priorFileName,
    priorBaseline,
    baseDisambiguation,
    disambiguation,
    selectedOptions,
    confirmedArbitrations,
    userDisambigPatches,
    llmDisambigPatch,
    llmSynthPatch,
    docFieldOverrides,
    segmentOverrides,
  ]);

  const handleImportWorkspaceJson = useCallback(
    (jsonText: string, guardToken?: string) => {
      if (!isGuardTokenValid(guardToken)) return;
      if (new TextEncoder().encode(jsonText).byteLength > MAX_SNAPSHOT_JSON_BYTES) {
        setErrorMessage('快照文件超过 50 MB 大小上限，请检查后重新选择。');
        return;
      }

      try {
        const parsed = JSON.parse(jsonText, snapshotJsonReviver) as {
          version?: number;
          ledger?: CanonicalAnnualLedger;
          bundle?: IngestionBundle | null;
          priorFileName?: string | null;
          priorBaseline?: PriorDocxBaseline | null;
          baseDisambiguation?: DisambiguationResult | null;
          disambiguation?: DisambiguationResult | null;
          selectedOptions?: Record<string, string>;
          confirmedArbitrations?: Record<string, string>;
          userDisambigPatches?: LlmDisambiguationPatch[];
          llmDisambigPatch?: LlmDisambiguationPatch | null;
          llmSynthPatch?: LlmSynthesisPatch | null;
          docFieldOverrides?: Partial<Record<EditableDocField, string>>;
          segmentOverrides?: Record<string, SegmentOverridePatch>;
          draftsByMonth?: Record<number, PersistedMonthInlineDraft>;
        };
        const candidateLedger = parsed?.ledger;
        if (
          !candidateLedger ||
          typeof candidateLedger !== 'object' ||
          !candidateLedger.meta ||
          typeof candidateLedger.meta !== 'object' ||
          !candidateLedger.document ||
          typeof candidateLedger.document !== 'object' ||
          !candidateLedger.document.categorySegments ||
          typeof candidateLedger.document.categorySegments !== 'object' ||
          !candidateLedger.categories ||
          typeof candidateLedger.categories !== 'object' ||
          !Array.isArray(candidateLedger.coveredMonths) ||
          !Array.isArray(candidateLedger.projects) ||
          !Array.isArray(candidateLedger.arbitrations) ||
          !ITEI_CATEGORIES.every((cat) => Boolean(candidateLedger.categories[cat.id]))
        ) {
          setErrorMessage('快照文件缺少年度汇总结构，请检查文件是否完整');
          return;
        }

        const normalizedInputLedger = normalizeSnapshotLedgerAttachments(candidateLedger);
        const restoredDocOverrides = parsed.docFieldOverrides ?? {};
        const restoredSegOverrides: Record<string, SegmentOverridePatch> = {
          ...extractSegmentOverridesFromLedger(normalizedInputLedger),
          ...(parsed.segmentOverrides ?? {}),
        };
        const restoredLedger = applyUserDocumentOverrides(
          normalizedInputLedger,
          restoredDocOverrides,
          restoredSegOverrides,
        );

        const hasFullBundleReports =
          Boolean(parsed.bundle?.reports) && parsed.bundle!.reports.length > 0;
        const nextSeeds = hasFullBundleReports
          ? parsed.bundle!.reports
          : synthesizeSeedReportsFromLegacyLedger(restoredLedger);

        const empKeyName = !isPlaceholderEmployeeName(restoredLedger.meta.employeeName)
          ? restoredLedger.meta.employeeName.trim()
          : '未填姓名';
        const restoredYear = restoredLedger.meta.year || DEFAULT_YEAR;
        const partKey = `${empKeyName}::${restoredYear}`;

        const nextBundle = parsed.bundle && parsed.disambiguation ? parsed.bundle : null;
        const nextBaseDis =
          parsed.bundle && parsed.disambiguation
            ? (parsed.baseDisambiguation ?? parsed.disambiguation)
            : null;
        const nextDis = parsed.bundle && parsed.disambiguation ? parsed.disambiguation : null;
        const nextSelOpts =
          parsed.bundle && parsed.disambiguation ? (parsed.selectedOptions ?? {}) : {};
        const nextConfirmedArbs = sanitizeConfirmedArbitrations(parsed.confirmedArbitrations);
        const nextUserPatches =
          parsed.bundle && parsed.disambiguation ? (parsed.userDisambigPatches ?? []) : [];

        const restoredWs: SavedPartitionWorkspace = {
          key: partKey,
          label: formatPartitionLabel(restoredLedger.meta.employeeName, restoredYear),
          employeeName: restoredLedger.meta.employeeName,
          year: restoredYear,
          yearLocked: true,
          isFrozen: true,
          seedReports: nextSeeds,
          monthlyFiles: [],
          filesByMonth: {},
          priorFileName: parsed.priorFileName ?? null,
          priorBuffer: null,
          priorBaseline: parsed.priorBaseline ?? null,
          meta: restoredLedger.meta,
          bundle: nextBundle,
          baseDisambiguation: nextBaseDis,
          disambiguation: nextDis,
          selectedOptions: nextSelOpts,
          confirmedArbitrations: nextConfirmedArbs,
          userDisambigPatches: nextUserPatches,
          llmDisambigPatch: parsed.llmDisambigPatch ?? null,
          llmSynthPatch: parsed.llmSynthPatch ?? null,
          docFieldOverrides: restoredDocOverrides,
          segmentOverrides: restoredSegOverrides,
          draftsByMonth: parsed.draftsByMonth ?? {},
          ledger: restoredLedger,
        };

        // Commit state swap ONLY after full validation and workspace reconstruction succeeded
        cancelPendingAutoSave();
        accountEpochRef.current += 1;
        userMutationSeqRef.current += 1;
        clearWorkspaceStateInternal();
        hasEnteredWorkbenchRef.current = true;
        setHasEnteredWorkbench(true);
        setHasVisitedWorkbench(true);
        applyPartitionToActiveState(restoredWs);
        setDataCheckOpen(countPendingArbitrations(restoredLedger, nextConfirmedArbs) > 0);
        setPartitionsByKey({ [partKey]: restoredWs });
        setCanvasView('word');
        setErrorMessage(null);
        setToastMessage(`已恢复「${restoredLedger.meta.employeeName || '考核人'}」的工作台进度。`);
      } catch {
        setErrorMessage('快照 JSON 格式无效，请确认文件未损坏后重试');
      }
    },
    [
      isGuardTokenValid,
      cancelPendingAutoSave,
      clearWorkspaceStateInternal,
      applyPartitionToActiveState,
    ],
  );

  const handleResetWorkspace = useCallback(() => {
    cancelPendingAutoSave();
    accountEpochRef.current += 1;
    userMutationSeqRef.current = 0;
    clearWorkspaceStateInternal();
    const scope = accountScopeRef.current;
    if (scope) {
      void purgeAccountWorkspaceState(scope);
      broadcastAccountSync({
        type: 'ACCOUNT_CLEARED',
        accountScope: scope,
        senderId: getTabSenderId(),
      });
    }
    setToastMessage('已清空当前账号工作台及本机缓存。');
  }, [cancelPendingAutoSave, clearWorkspaceStateInternal]);

  const handleTriggerLlmEnhance = useCallback(async () => {
    if (__ITEI_CANVAS_STANDALONE__) return;
    if (!bundle || !disambiguation || !ledger || llmStatus === 'running') return;

    const reqEpoch = workspaceEpochRef.current;
    const reqAccountEpoch = accountEpochRef.current;
    const rawBaseDis = baseDisambiguation ?? disambiguation;
    const preLlmDis = applyAllPatches(rawBaseDis, null, userDisambigPatches);

    setLlmStatus('running');
    setErrorMessage(null);

    try {
      const disRes = await fetch(resolveAnnualApiUrl('/disambiguate'), {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          year: ledger.meta.year,
          clusters: preLlmDis.clusters.map((c) => ({
            projectId: c.projectId,
            canonicalName: c.canonicalName,
            primaryCategoryId: c.primaryCategoryId,
            aliases: c.aliases,
            sampleTexts: c.actualSpans.slice(0, 4).map((s) => s.cleanedText),
            months: Array.from(new Set(c.actualSpans.map((s) => s.month))),
          })),
        }),
      });
      if (!disRes.ok) {
        const msg = await readApiErrorMessage(disRes);
        throw new Error(msg);
      }
      const nextDisPatch = (await disRes.json()) as LlmDisambiguationPatch;
      if (
        workspaceEpochRef.current !== reqEpoch ||
        accountEpochRef.current !== reqAccountEpoch
      ) {
        return;
      }

      // Immediately apply disambiguation patch and recompute intermediate ledger so /synthesize receives post-merge project IDs & hours
      const midDis = applyAllPatches(rawBaseDis, nextDisPatch, userDisambigPatches);
      const midSelections: Record<string, string> = {};
      for (const arb of midDis.arbitrations) {
        midSelections[arb.id] =
          selectedOptions[arb.id] || arb.selectedOptionId || arb.recommendedOptionId;
      }
      const midLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation: midDis,
        meta,
        priorBaseline,
        selectedOptions: midSelections,
        llmSynthesisPatch: null,
      });

      const synRes = await fetch(resolveAnnualApiUrl('/synthesize'), {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          year: midLedger.meta.year,
          employeeName: midLedger.meta.employeeName,
          department: midLedger.meta.department,
          totalAnnualDays: midLedger.totalAnnualDays,
          categories: ITEI_CATEGORIES.map((cat) => ({
            categoryId: cat.id,
            categoryName: cat.name,
            reconciledDays: midLedger.categories[cat.id].reconciledDays,
            projects: midLedger.categories[cat.id].projects.map((p) => ({
              projectId: p.projectId,
              canonicalName: p.canonicalName,
              shortCode: p.shortCode,
              activeMonths: p.activeMonths,
              startPhase: p.startPhase,
              currentPhase: p.currentPhase,
              totalDays: p.totalDays,
              monthlySummaries: Object.values(p.monthlyMatrix)
                .filter((m) => m.active)
                .map((m) => ({ month: m.month, text: m.summaryText })),
            })),
          })),
        }),
      });
      if (!synRes.ok) {
        const msg = await readApiErrorMessage(synRes);
        throw new Error(msg);
      }
      const nextSynPatch = (await synRes.json()) as LlmSynthesisPatch;
      if (
        workspaceEpochRef.current !== reqEpoch ||
        accountEpochRef.current !== reqAccountEpoch
      ) {
        return;
      }

      const finalRawLedger = recomputeLedgerWithArbitrations({
        bundle,
        disambiguation: midDis,
        meta,
        priorBaseline,
        selectedOptions: midSelections,
        llmSynthesisPatch: nextSynPatch,
      });
      const finalLedger = applyUserDocumentOverrides(
        finalRawLedger,
        docFieldOverrides,
        segmentOverrides,
      );

      if (
        workspaceEpochRef.current !== reqEpoch ||
        accountEpochRef.current !== reqAccountEpoch
      ) {
        return;
      }

      userMutationSeqRef.current += 1;
      setLlmDisambigPatch(nextDisPatch);
      setLlmSynthPatch(nextSynPatch);
      setDisambiguation(midDis);
      setSelectedOptions(midSelections);
      setLedger(finalLedger);
      setLlmStatus('ready');
      setToastMessage('智能润色已完成并同步更新成稿。');
    } catch (err) {
      if (
        workspaceEpochRef.current !== reqEpoch ||
        accountEpochRef.current !== reqAccountEpoch
      ) {
        return;
      }
      setErrorMessage(
        err instanceof Error ? `智能润色调用失败（${err.message}）` : '智能润色调用失败',
      );
      setLlmStatus('ready');
    }
  }, [
    bundle,
    disambiguation,
    baseDisambiguation,
    ledger,
    llmStatus,
    applyAllPatches,
    userDisambigPatches,
    selectedOptions,
    meta,
    priorBaseline,
    docFieldOverrides,
    segmentOverrides,
  ]);

  const handleUpdateSegment = useCallback(
    (segmentId: string, patch: Partial<Pick<RevisionSegment, 'mode' | 'customText'>>) => {
      userMutationSeqRef.current += 1;
      setLedger((prev) => {
        if (!prev) return prev;
        let matchedKey: string | null = null;
        let matchedAnchorSpans: string[] = [];
        let matchedCanonicalName: string | undefined;
        const projById = new Map(prev.projects.map((p) => [p.projectId, p]));
        const nextSegments = { ...prev.document.categorySegments };
        for (const cat of ITEI_CATEGORIES) {
          nextSegments[cat.id] = (nextSegments[cat.id] ?? []).map((seg) => {
            if (seg.segmentId === segmentId) {
              matchedKey = getSegmentOverrideKey(seg);
              matchedAnchorSpans = seg.provenance.map((p) => p.spanId).filter(Boolean);
              if (seg.projectId) {
                matchedCanonicalName = projById.get(seg.projectId)?.canonicalName;
              }
              return applyPatchToRevisionSegment(seg, patch);
            }
            return seg;
          });
        }
        setSegmentOverrides((prevOverrides) => {
          const baseExisting =
            (matchedKey ? prevOverrides[matchedKey] : undefined) ??
            prevOverrides[segmentId] ??
            {};
          const mergedPatch: SegmentOverridePatch = {
            ...baseExisting,
            ...patch,
            ...(matchedAnchorSpans.length > 0 ? { anchorSpanIds: matchedAnchorSpans } : {}),
            ...(matchedCanonicalName ? { canonicalName: matchedCanonicalName } : {}),
          };
          return {
            ...prevOverrides,
            ...(matchedKey ? { [matchedKey]: mergedPatch } : {}),
            [segmentId]: mergedPatch,
          };
        });
        return {
          ...prev,
          document: {
            ...prev.document,
            categorySegments: nextSegments,
          },
        };
      });
    },
    [],
  );

  const handleUpdateDocField = useCallback((field: EditableDocField, value: string) => {
    userMutationSeqRef.current += 1;
    setDocFieldOverrides((prev) => ({
      ...prev,
      [field]: value,
    }));
    setLedger((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        document: {
          ...prev.document,
          [field]: value,
        },
      };
    });
  }, []);

  const handleAcceptAllRevisions = useCallback(() => {
    userMutationSeqRef.current += 1;
    setLedger((prev) => {
      if (!prev) return prev;
      const projById = new Map(prev.projects.map((p) => [p.projectId, p]));
      const acceptedKeys: Record<string, SegmentOverridePatch> = {};
      const nextSegments = { ...prev.document.categorySegments };
      for (const cat of ITEI_CATEGORIES) {
        nextSegments[cat.id] = (nextSegments[cat.id] ?? []).map((seg) => {
          if (seg.mode === 'pending') {
            const anchorSpanIds = seg.provenance.map((p) => p.spanId).filter(Boolean);
            const canonicalName = seg.projectId
              ? projById.get(seg.projectId)?.canonicalName
              : undefined;
            const entryPatch: SegmentOverridePatch = {
              mode: 'accepted',
              ...(anchorSpanIds.length > 0 ? { anchorSpanIds } : {}),
              ...(canonicalName ? { canonicalName } : {}),
            };
            acceptedKeys[getSegmentOverrideKey(seg)] = entryPatch;
            acceptedKeys[seg.segmentId] = entryPatch;
            return { ...seg, mode: 'accepted' };
          }
          return seg;
        });
      }
      if (Object.keys(acceptedKeys).length > 0) {
        setSegmentOverrides((prevOverrides) => {
          const next = { ...prevOverrides };
          for (const [k, p] of Object.entries(acceptedKeys)) {
            next[k] = { ...(next[k] ?? {}), ...p };
          }
          return next;
        });
      }
      return {
        ...prev,
        document: {
          ...prev.document,
          categorySegments: nextSegments,
        },
      };
    });
    setToastMessage('已将全部段落标记为已审阅。');
  }, []);

  const partitionOptions: PartitionOptionItem[] = useMemo(() => {
    const keys = Object.keys(partitionsByKey);
    if (keys.length <= 1) return [];
    return keys.map((key) => {
      if (key === activePartitionKey && ledger) {
        return {
          key,
          label: formatPartitionLabel(ledger.meta.employeeName, ledger.meta.year),
        };
      }
      return {
        key,
        label: partitionsByKey[key].label,
      };
    });
  }, [partitionsByKey, activePartitionKey, ledger]);

  const baseFileStem = ledger
    ? `${ledger.meta.employeeName || '考核人'}${ledger.meta.year}年度`
    : '仪综所年度总结';

  const handleExportXlsx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('xlsx');
    setErrorMessage(null);
    try {
      const bytes = await exportAnnualXlsx(ledger);
      triggerBrowserDownload(
        bytes,
        `${baseFileStem}年度工作台账.xlsx`,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      );
      setToastMessage(`导出完成：${baseFileStem}年度工作台账.xlsx`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? `导出年度台账失败：${err.message}` : '导出年度台账失败');
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleExportCleanDocx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('docx-clean');
    setErrorMessage(null);
    try {
      const bytes = await exportAnnualDocx(ledger, { trackChangesMode: false });
      triggerBrowserDownload(
        bytes,
        `${baseFileStem}年终考核表.docx`,
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      );
      setToastMessage(`导出完成：${baseFileStem}年终考核表.docx`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? `导出考核表失败：${err.message}` : '导出考核表失败');
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleExportPptx = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('pptx');
    setErrorMessage(null);
    try {
      const bytes = await exportAnnualPptx(ledger);
      triggerBrowserDownload(
        bytes,
        `${baseFileStem}述职报告.pptx`,
        'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      );
      setToastMessage(`导出完成：${baseFileStem}述职报告.pptx`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? `导出述职报告失败：${err.message}` : '导出述职报告失败');
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleExportAllZip = useCallback(async () => {
    if (!ledger) return;
    setBusyExport('zip');
    setErrorMessage(null);
    try {
      const [xlsxBytes, cleanDocxBytes, pptxBytes] = await Promise.all([
        exportAnnualXlsx(ledger),
        exportAnnualDocx(ledger, { trackChangesMode: false }),
        exportAnnualPptx(ledger),
      ]);
      const zip = new JSZip();
      zip.file(`${baseFileStem}年终考核表.docx`, cleanDocxBytes);
      zip.file(`${baseFileStem}年度工作台账.xlsx`, xlsxBytes);
      zip.file(`${baseFileStem}述职报告.pptx`, pptxBytes);
      const zipBytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
      triggerBrowserDownload(zipBytes, `${baseFileStem}年度工作总结材料.zip`, 'application/zip');
      setToastMessage(`导出完成：${baseFileStem}年度工作总结材料.zip（含考核表、台账、述职 PPT）`);
    } catch (err) {
      setErrorMessage(err instanceof Error ? `打包导出失败：${err.message}` : '打包导出失败');
    } finally {
      setBusyExport(null);
    }
  }, [ledger, baseFileStem]);

  const handleEnterWorkbench = useCallback(() => {
    if (!ledger || !activePartitionKey) return;
    userMutationSeqRef.current += 1;
    hasEnteredWorkbenchRef.current = true;
    setHasEnteredWorkbench(true);
    setHasVisitedWorkbench(true);
    setIsActiveFrozen(true);
    const snap = snapshotCurrentActiveWorkspace();
    if (snap) {
      const frozenSnap: SavedPartitionWorkspace = { ...snap, isFrozen: true };
      liveUploadContextRef.current = {
        ...liveUploadContextRef.current,
        activeSnapshot: frozenSnap,
        partitionsByKey: {
          ...liveUploadContextRef.current.partitionsByKey,
          [frozenSnap.key]: frozenSnap,
        },
      };
      setPartitionsByKey((prev) => ({
        ...prev,
        [frozenSnap.key]: frozenSnap,
      }));
    }
    setInvalidBatchFilenames([]);
    setDuplicateFileNotices([]);
    setPendingMonthReplacements([]);
    const remaining = ledger.arbitrations.filter((a) => !confirmedArbitrationSet.has(a.id)).length;
    setDataCheckOpen(remaining > 0);
    setErrorMessage(null);
  }, [ledger, activePartitionKey, snapshotCurrentActiveWorkspace, confirmedArbitrationSet]);

  const handleJumpToSection = useCallback((anchorId: string) => {
    setActiveAnchorId(anchorId);
    setCanvasView('word');
    const scrollNow = () => {
      const target = document.getElementById(anchorId);
      if (target && typeof target.scrollIntoView === 'function') {
        target.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    };
    if (typeof requestAnimationFrame === 'function') {
      requestAnimationFrame(scrollNow);
    } else {
      scrollNow();
    }
  }, []);

  const showWorkbench = Boolean(ledger && isActiveFrozen);
  const showSidePanels = showWorkbench && canvasView !== 'pptx';
  const showRightCheckPanel = showSidePanels && dataCheckOpen;
  const activeReplacementPrompt = pendingMonthReplacements[0] ?? null;

  return (
    <div className={`itei-app-shell ${showWorkbench ? 'is-workbench' : ''}`.trim()}>
      <AppHeader
        ledger={showWorkbench ? ledger : null}
        canvasView={canvasView}
        onChangeCanvasView={setCanvasView}
        onBackToCalendar={undefined}
        dataCheckOpen={dataCheckOpen}
        pendingCheckCount={pendingCheckCount}
        onToggleDataCheck={showWorkbench ? () => setDataCheckOpen((v) => !v) : undefined}
        llmStatus={llmStatus}
        onTriggerLlmEnhance={
          showWorkbench && llmStatus === 'ready' ? handleTriggerLlmEnhance : undefined
        }
        onExportXlsx={handleExportXlsx}
        onExportCleanDocx={handleExportCleanDocx}
        onExportPptx={handleExportPptx}
        onExportAllZip={handleExportAllZip}
        busyExport={busyExport}
        partitions={partitionOptions}
        activePartitionKey={activePartitionKey}
        onSelectPartition={handleSelectPartition}
        viewer={viewer}
        saveStatus={saveStatus}
        onRetrySave={handleRetrySave}
      />

      {errorMessage ? (
        <div className="itei-notice-bar itei-notice-error" role="alert">
          <span className="itei-notice-text">
            <IconAlertCircle size={16} stroke={2} aria-hidden="true" />
            <span>错误：{errorMessage}</span>
          </span>
          <button
            type="button"
            className="itei-icon-btn"
            aria-label="关闭错误提示"
            onClick={() => setErrorMessage(null)}
          >
            <IconX size={15} stroke={2} aria-hidden="true" />
          </button>
        </div>
      ) : null}

      {toastMessage ? (
        <div className="itei-notice-bar itei-notice-info" role="status">
          <span>{toastMessage}</span>
          <button
            type="button"
            className="itei-icon-btn"
            aria-label="关闭状态提示"
            onClick={() => setToastMessage(null)}
          >
            <IconX size={15} stroke={2} aria-hidden="true" />
          </button>
        </div>
      ) : null}

      {!showWorkbench || !ledger ? (
        <EmptyImportLanding
          isProcessing={isProcessing}
          bundle={bundle}
          ledger={ledger}
          onUploadMonthly={(files, token) => void handleUploadMonthly(files, token)}
          onRemoveMonth={(month) => void handleRemoveMonthByNumber(month)}
          onEnterWorkbench={handleEnterWorkbench}
          onUploadError={(msg) => setErrorMessage(msg)}
          onBatchFilenameRejected={(names) => setInvalidBatchFilenames(names)}
          onCaptureGuardToken={captureGuardToken}
          onIsGuardTokenValid={isGuardTokenValid}
        />
      ) : (
        <div
          className={`itei-workbench ${
            canvasView === 'pptx'
              ? 'is-ppt-view'
              : showRightCheckPanel
                ? 'is-right-open'
                : 'is-right-closed'
          }`.trim()}
        >
          {showSidePanels ? (
            <WorkbenchSidebar
              key={activePartitionKey ?? 'workspace-default'}
              canvasView={canvasView}
              ledger={ledger}
              bundle={bundle}
              monthlyFiles={monthlyFiles}
              isFrozen={isActiveFrozen}
              isProcessing={isProcessing}
              activeAnchorId={activeAnchorId}
              onJumpToSection={handleJumpToSection}
              onUploadError={(msg) => setErrorMessage(msg)}
              onCaptureGuardToken={captureGuardToken}
              onIsGuardTokenValid={isGuardTokenValid}
            />
          ) : null}

          <main className="itei-canvas" aria-label="年度成稿主工作区">
            {canvasView === 'word' ? (
              <AssessmentWordView
                key={activePartitionKey ?? 'workspace-default'}
                partitionKey={activePartitionKey ?? 'workspace-default'}
                ledger={ledger}
                onUpdateSegment={handleUpdateSegment}
                onUpdateDocField={handleUpdateDocField}
                onChangeMeta={(nextMeta) => handleChangeMeta(nextMeta)}
              />
            ) : canvasView === 'excel' ? (
              <ExcelLedgerInlinePreview ledger={ledger} />
            ) : (
              <PptxDeckInlinePreview ledger={ledger} />
            )}
          </main>

          {showRightCheckPanel ? (
            <DataCheckPanel
              ledger={ledger}
              canMutateDisambiguation={bundle !== null && disambiguation !== null}
              confirmedIds={confirmedArbitrationSet}
              onSelectArbitration={handleSelectArbitration}
              onConfirmArbitration={handleConfirmArbitration}
              onAcceptAllRecommended={handleAcceptAllRecommended}
              onClose={() => setDataCheckOpen(false)}
            />
          ) : null}
        </div>
      )}

      {/* 批量命名拦截 / 重复文件 Hash 拦截 / 同月份替换确认（按优先级单层展示） */}
      {invalidBatchFilenames.length > 0 ? (
        <div
          className="itei-modal-backdrop"
          onClick={() => setInvalidBatchFilenames([])}
        >
          <div
            className="itei-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="itei-invalid-batch-title"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="itei-modal-head">
              <h3 id="itei-invalid-batch-title" className="itei-modal-title">
                批量上传文件名不符合规范
              </h3>
            </div>
            <div className="itei-modal-body">
              <p className="itei-modal-text">
                以下文件不符合「姓名-月份」命名格式（例如：陈实-1月、陈实-04），已被自动拦截。请修改文件名后重新批量上传，或直接点击下方对应月份槽位逐个上传：
              </p>
              <ul className="itei-modal-alert-list">
                {invalidBatchFilenames.map((name, idx) => (
                  <li key={`${name}-${idx}`}>{name}</li>
                ))}
              </ul>
            </div>
            <div className="itei-modal-actions">
              <button
                type="button"
                className="itei-btn-primary itei-btn-sm"
                onClick={() => setInvalidBatchFilenames([])}
              >
                <span>我知道了</span>
              </button>
            </div>
          </div>
        </div>
      ) : duplicateFileNotices.length > 0 ? (
        <div
          className="itei-modal-backdrop"
          onClick={() => setDuplicateFileNotices([])}
        >
          <div
            className="itei-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="itei-dup-hash-title"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="itei-modal-head">
              <h3 id="itei-dup-hash-title" className="itei-modal-title">
                检测到重复文件，已自动拦截
              </h3>
            </div>
            <div className="itei-modal-body">
              <p className="itei-modal-text">
                以下文件内容与已上传月报完全一致（文件 Hash 相同），已自动跳过，避免重复累计工时：
              </p>
              <ul className="itei-modal-alert-list">
                {duplicateFileNotices.map((item, idx) => (
                  <li key={`${item.incomingLabel}-${item.matchedDisplayName}-${idx}`}>
                    {`「${item.incomingLabel}」与已上传的「${item.matchedDisplayName}」完全一致（文件 Hash 相同），已自动跳过`}
                  </li>
                ))}
              </ul>
            </div>
            <div className="itei-modal-actions">
              <button
                type="button"
                className="itei-btn-primary itei-btn-sm"
                onClick={() => setDuplicateFileNotices([])}
              >
                <span>我知道了</span>
              </button>
            </div>
          </div>
        </div>
      ) : activeReplacementPrompt ? (
        <div
          className="itei-modal-backdrop"
          onClick={handleCancelMonthReplacement}
        >
          <div
            className="itei-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="itei-replace-month-title"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="itei-modal-head">
              <h3 id="itei-replace-month-title" className="itei-modal-title">
                确认替换已有月份文件
              </h3>
            </div>
            <div className="itei-modal-body">
              <p className="itei-modal-text">
                {`${activeReplacementPrompt.month} 月已存在「${activeReplacementPrompt.existingDisplayName}」，是否用新上传的文件替换？确认后将覆盖该月数据，取消则保留原文件。`}
              </p>
              {pendingMonthReplacements.length > 1 ? (
                <p className="itei-caption itei-modal-subnote">
                  {`还有 ${pendingMonthReplacements.length - 1} 份同月份文件待逐一确认`}
                </p>
              ) : null}
            </div>
            <div className="itei-modal-actions">
              <button
                type="button"
                className="itei-btn itei-btn-sm"
                onClick={handleCancelMonthReplacement}
              >
                <span>取消保留原文件</span>
              </button>
              <button
                type="button"
                className="itei-btn-primary itei-btn-sm"
                onClick={() => void handleConfirmMonthReplacement()}
              >
                <span>确认替换</span>
              </button>
            </div>
          </div>
        </div>
      ) : null}

      <footer className="itei-footer">
        <span className="itei-footer-deco" aria-hidden="true" />
        <span className="itei-footer-item">{meta.year} 年度</span>
        <span className="itei-footer-item itei-footer-center">
          机械工业仪器仪表综合技术经济研究所（ITEI）
        </span>
      </footer>
    </div>
  );
}
