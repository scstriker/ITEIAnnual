import type {
  CanonicalAnnualLedger,
  DisambiguationResult,
  IngestionBundle,
  LlmDisambiguationPatch,
  LlmSynthesisPatch,
  MonthlyFileInput,
  MonthlyReportParsed,
  PriorDocxBaseline,
  UserMetaSupplement,
} from './contract';
import { ingestMonthlyFiles, isPlaceholderEmployeeName } from './ingest';
import { parsePriorAnnualDocx } from './priorDocxParser';
import {
  applyLlmDisambiguationPatch,
  disambiguateProjects,
  type DisambiguationPatchInput,
} from './disambiguate';
import { reconcileAnnualLedger } from './reconcile';
import { assembleCanonicalLedger } from './synthesize';

export interface PipelineBuildOptions {
  monthlyFiles: MonthlyFileInput[];
  seedReports?: MonthlyReportParsed[];
  priorDocxBuffer?: ArrayBuffer | Uint8Array | null;
  priorBaseline?: PriorDocxBaseline | null;
  metaOverrides?: Partial<UserMetaSupplement>;
  selectedArbitrationOptions?: Record<string, string>;
  llmDisambiguationPatch?: DisambiguationPatchInput | LlmDisambiguationPatch | null;
  llmSynthesisPatch?: LlmSynthesisPatch | null;
}

export interface PipelineStageState {
  bundle: IngestionBundle;
  priorBaseline: PriorDocxBaseline | null;
  disambiguation: DisambiguationResult;
  resolvedMeta: UserMetaSupplement;
  ledger: CanonicalAnnualLedger;
}

/**
 * 端到端确定性 + 可选大模型补丁流水线编排器
 */
export async function runAnnualSynthesisPipeline(
  options: PipelineBuildOptions
): Promise<PipelineStageState> {
  const priorBaseline = options.priorDocxBuffer
    ? await parsePriorAnnualDocx(options.priorDocxBuffer)
    : (options.priorBaseline ?? null);

  const targetYear =
    typeof options.metaOverrides?.year === 'number' &&
    Number.isFinite(options.metaOverrides.year) &&
    options.metaOverrides.year > 0
      ? options.metaOverrides.year
      : undefined;

  const bundle = await ingestMonthlyFiles(options.monthlyFiles, targetYear, {
    seedReports: options.seedReports,
  });

  let disambiguation = disambiguateProjects(bundle, priorBaseline);
  if (options.llmDisambiguationPatch) {
    disambiguation = applyLlmDisambiguationPatch(disambiguation, options.llmDisambiguationPatch);
  }

  const resolvedMeta: UserMetaSupplement = {
    year: targetYear || bundle.year || 2026,
    employeeName:
      (!isPlaceholderEmployeeName(options.metaOverrides?.employeeName)
        ? options.metaOverrides?.employeeName?.trim()
        : '') ||
      (!isPlaceholderEmployeeName(bundle.employeeName) ? bundle.employeeName : '') ||
      (!isPlaceholderEmployeeName(priorBaseline?.employeeName) ? priorBaseline?.employeeName : '') ||
      '待填姓名',
    department:
      options.metaOverrides?.department?.trim() ||
      priorBaseline?.department ||
      bundle.department?.trim() ||
      '传感与仪器中心',
    jobTitle:
      options.metaOverrides?.jobTitle?.trim() ||
      priorBaseline?.jobTitle ||
      '工程师',
    annualGoalsOverviewOverride: options.metaOverrides?.annualGoalsOverviewOverride,
    categoryGoalsOverride: options.metaOverrides?.categoryGoalsOverride,
    horizontalContractCount: options.metaOverrides?.horizontalContractCount,
    horizontalRevenueWan: options.metaOverrides?.horizontalRevenueWan,
    selfEvaluationOverride: options.metaOverrides?.selfEvaluationOverride,
    effortDirectionsOverride: options.metaOverrides?.effortDirectionsOverride,
    suggestionsOverride: options.metaOverrides?.suggestionsOverride,
    attachments: options.metaOverrides?.attachments,
  };

  const ledgerCore = reconcileAnnualLedger({
    bundle,
    disambiguation,
    meta: resolvedMeta,
    priorBaseline,
    selectedOptions: options.selectedArbitrationOptions,
  });

  const ledger = assembleCanonicalLedger(
    ledgerCore,
    priorBaseline,
    options.llmSynthesisPatch ?? null
  );

  return {
    bundle,
    priorBaseline,
    disambiguation,
    resolvedMeta,
    ledger,
  };
}

/**
 * 在已有解析与消歧结果基础上，因用户切换仲裁单选项而瞬时重算统一台账
 */
export function recomputeLedgerWithArbitrations(params: {
  bundle: IngestionBundle;
  disambiguation: DisambiguationResult;
  meta: UserMetaSupplement;
  priorBaseline: PriorDocxBaseline | null;
  selectedOptions: Record<string, string>;
  llmSynthesisPatch?: LlmSynthesisPatch | null;
}): CanonicalAnnualLedger {
  const ledgerCore = reconcileAnnualLedger({
    bundle: params.bundle,
    disambiguation: params.disambiguation,
    meta: params.meta,
    priorBaseline: params.priorBaseline,
    selectedOptions: params.selectedOptions,
  });
  return assembleCanonicalLedger(
    ledgerCore,
    params.priorBaseline,
    params.llmSynthesisPatch ?? null
  );
}
