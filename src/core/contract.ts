/**
 * ITEIAnnual 核心领域契约（Single Source of Truth）
 * 所有解析、消歧、状态机归并、公文合成、三端导出、前端预览与 Worker 接口均严格遵循本契约。
 */

export type ITEICategoryId = 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8;

export interface ITEICategoryDef {
  id: ITEICategoryId;
  name: string;
  fullLabel: string; // 例如 "（1）纵向项目执行"
  monthlyLabel: string; // 例如 "1. 纵向项目执行"
  includedInAnnualGoals: boolean; //《仪综所考核表》年初工作目标仅列（1）~（7），不含（8）其他
}

export const ITEI_CATEGORIES: readonly ITEICategoryDef[] = [
  { id: 1, name: '纵向项目执行', fullLabel: '（1）纵向项目执行', monthlyLabel: '1. 纵向项目执行', includedInAnnualGoals: true },
  { id: 2, name: '纵向项目申报', fullLabel: '（2）纵向项目申报', monthlyLabel: '2. 纵向项目申报', includedInAnnualGoals: true },
  { id: 3, name: '横向项目执行', fullLabel: '（3）横向项目执行', monthlyLabel: '3. 横向项目执行', includedInAnnualGoals: true },
  { id: 4, name: '横向项目策划', fullLabel: '（4）横向项目策划', monthlyLabel: '4. 横向项目策划', includedInAnnualGoals: true },
  { id: 5, name: '政府支撑', fullLabel: '（5）政府支撑', monthlyLabel: '5. 政府支撑', includedInAnnualGoals: true },
  { id: 6, name: '实验室和平台运维', fullLabel: '（6）实验室和平台运维', monthlyLabel: '6. 实验室和平台运维', includedInAnnualGoals: true },
  { id: 7, name: '标准化工作', fullLabel: '（7）标准化工作', monthlyLabel: '7. 标准化工作', includedInAnnualGoals: true },
  { id: 8, name: '其他', fullLabel: '（8）其他', monthlyLabel: '8. 其他', includedInAnnualGoals: false },
] as const;

export const ITEI_CATEGORY_MAP: Record<ITEICategoryId, ITEICategoryDef> = {
  1: ITEI_CATEGORIES[0],
  2: ITEI_CATEGORIES[1],
  3: ITEI_CATEGORIES[2],
  4: ITEI_CATEGORIES[3],
  5: ITEI_CATEGORIES[4],
  6: ITEI_CATEGORIES[5],
  7: ITEI_CATEGORIES[6],
  8: ITEI_CATEGORIES[7],
};

// ============================================================================
// 1. 月度 XLSX 解析与脏数据探针契约 (src/core/ingest.ts)
// ============================================================================

export type MonthInferenceSource = 'sheet_period' | 'filename' | 'slot' | 'fallback';

export type YearInferenceSource = 'sheet_period' | 'filename' | 'fallback';

export interface MonthlyFileInput {
  filename: string;
  buffer: ArrayBuffer | Uint8Array;
  /** 浏览器 File.lastModified 毫秒时间戳（可选元信息，不用于推算考评月份） */
  lastModified?: number;
  /** 单月格子显式绑定的目标月份（1..12，优先于表头和文件名） */
  targetMonth?: number;
}

export interface RawWorkItem {
  spanId: string; // 唯一不可变溯源 ID，例如 "M07#actual.cat6.i1"
  month: number; // 1..12
  sheetName: string;
  cellRef: string; // 例如 "B8"
  section: 'actual' | 'plan'; // R3:R10 为 actual，R13:R20 为 plan
  categoryId: ITEICategoryId;
  itemIndex: number; // 单元格内拆分序号（0-based）
  rawText: string; // 原始拆分片段（保留尾随 -X 标记前文本）
  cleanedText: string; // 去除序号前缀与末尾 "- X" 工时标记后的纯净业务表述
  extractedTitleHint?: string; // 若检测到【简称】、[项目名]、《标准名》或冒号前短标题则提取
  itemizedDays: number | null; // 从子项尾部 "- 3" / "-2.5" / "（3天）" 提取的分项工时；未标则为 null
  categoryCellDays: number; // 对应 C 列该分类填报的账面小计天数
  isTruncatedFragment: boolean; // 如 7月 B7 "(1) 原子级" 半截残缺废片
}

export interface SheetProjectRow {
  month: number;
  tableType: 'longitudinal' | 'horizontal' | 'industrialization';
  name: string;
  projectTypeOrSource?: string;
  contractAmountWan?: number | null;
  receivedAmountWan?: number | null;
}

export interface SheetIpRow {
  month: number;
  title: string;
  venue?: string;
  issue?: string;
  authors?: string;
  rank?: string;
  grantNo?: string;
}

export type IngestionAnomalyType =
  | 'HOURS_MISMATCH' // B列分项工时之和 ≠ C列分类小计
  | 'FORMULA_HARDCODE_DIFF' // C11 合计值与 sum(C3:C10) 不一致或混用硬编码提示
  | 'PHANTOM_HOURS' // B列无文本但 C列填了 >0 工时（如 9月 B10 空但 C10=2）
  | 'TRUNCATED_FRAGMENT' // 未写完的半截废片（如 7月 B7 "(1) 原子级"）
  | 'MISSING_EMPLOYEE_NAME' // A2 仅填 "姓名：" 未填姓名，已自动回退识别
  | 'STALE_SHEET2_DATE' // Sheet2 残留上年度或旧月份考核周期字符串
  | 'BROKEN_SHEET2_BANNER' // Sheet2 删行导致“测业转化”横幅错位覆盖表头
  | 'MISSING_MONTHS' // 全年缺失部分月份（如缺 11、12 月）
  | 'DUPLICATE_MONTH_OVERRIDDEN'; // 同月份重复上传已按后者覆盖

export interface IngestionAnomaly {
  id: string;
  type: IngestionAnomalyType;
  severity: 'info' | 'warning' | 'error';
  month?: number;
  categoryId?: ITEICategoryId;
  cellRef?: string;
  spanId?: string;
  message: string;
  cellDays?: number;
  itemizedSumDays?: number;
  recommendedDays?: number;
}

export interface MonthlyReportParsed {
  month: number;
  yearHint: number;
  filename: string;
  employeeName: string;
  periodText: string;
  monthSource?: MonthInferenceSource;
  yearSource?: YearInferenceSource;
  fileHash?: string;
  displayName?: string;
  categoryActualDays: Record<ITEICategoryId, number>; // C3:C10 账面值
  categoryItemizedSumDays: Record<ITEICategoryId, number | null>; // B3:B10 分项提取和（无任何分项标记则为 null）
  reportedTotalDays: number; // C11 读取值
  computedCategorySumDays: number; // sum(C3:C10)
  hasFormulaOnTotal: boolean;
  actualItems: RawWorkItem[];
  planItems: RawWorkItem[];
  projectRows: SheetProjectRow[];
  ipRows: SheetIpRow[];
  anomalies: IngestionAnomaly[];
}

export interface IngestionBundle {
  year: number;
  employeeName: string;
  coveredMonths: number[];
  missingMonths: number[];
  reports: MonthlyReportParsed[]; // 按 month 升序排列
  allAnomalies: IngestionAnomaly[];
}

// ============================================================================
// 2. 上年度考核表 DOCX 基线提取契约 (src/core/priorDocxParser.ts)
// ============================================================================

export interface PriorDocxBaseline {
  year: number | null;
  employeeName: string;
  department: string;
  jobTitle: string;
  annualGoalsOverview: string;
  categoryGoals: Partial<Record<ITEICategoryId, string>>;
  knownProjectAliases: Array<{
    canonicalCode: string; // 如 "22超声"、"光子CT（PCCT）专题报告"
    categoryId: ITEICategoryId;
    snippet: string;
  }>;
  selfEvaluationSample?: string;
  effortDirectionsSample?: string;
  suggestionsSample?: string;
  embeddedMediaCount: number;
}

// ============================================================================
// 3. 跨月语义消歧、裂变演进图与仲裁契约 (src/core/disambiguate.ts)
// ============================================================================

export type ProjectPhase =
  | '立项论证'
  | '调研设计'
  | '原型研发'
  | '系统迭代'
  | '测试验证'
  | '验收交付'
  | '持续运维';

export const PROJECT_PHASE_ORDER: Record<ProjectPhase, number> = {
  立项论证: 1,
  调研设计: 2,
  原型研发: 3,
  系统迭代: 4,
  测试验证: 5,
  验收交付: 6,
  持续运维: 7,
};

export type ArbitrationKind =
  | 'HOURS_CONFLICT' // B列分项和 vs C列小计冲突
  | 'PHANTOM_HOURS_CONFIRM' // 无文本幽灵工时是否保留计入类别总工时
  | 'ENTITY_MERGE' // 跨月更名/简称归并确认
  | 'CATEGORY_DRIFT' // 同一项目跨业务类别游移的主归属裁定
  | 'FRAGMENT_DISCARD' // 残缺半截废片是否丢弃
  | 'PHASE_REGRESSION'; // 阶段非单调回退确认

export interface ArbitrationOption {
  optionId: string;
  label: string;
  description: string;
  payload: Record<string, string | number | boolean>;
}

export interface ArbitrationItem {
  id: string;
  kind: ArbitrationKind;
  title: string;
  summary: string;
  confidence: number; // 0..1
  month?: number;
  categoryId?: ITEICategoryId;
  projectId?: string;
  evidenceSpans: string[]; // 关联 spanId 列表
  evidenceQuotes: string[]; // 人类可读原始摘录，如 "[7月 B8] (1)...-2 (2)...-3..."
  options: ArbitrationOption[];
  recommendedOptionId: string;
  selectedOptionId: string;
}

export interface DisambiguatedCluster {
  projectId: string;
  canonicalName: string;
  shortCode?: string; // 纵向课题简称如 "22超声"、"23球管可靠性" 或系统英文名 "MDES"
  aliases: string[];
  primaryCategoryId: ITEICategoryId;
  observedCategories: ITEICategoryId[];
  parentProjectId?: string; // 若由早期原型裂变而来（如 专项管理系统原型 -> 传感器专项管理系统）
  childProjectIds: string[];
  confidence: number;
  actualSpans: RawWorkItem[];
  planBridgeSpans: RawWorkItem[]; // 起到跨月别名桥接作用的下月计划条目
  mergeRationale: string;
}

export interface LlmDisambiguationPatch {
  merges?: Array<{
    targetCanonicalName: string;
    shortCode?: string;
    sourceProjectIds: string[];
    primaryCategoryId?: ITEICategoryId;
    rationale: string;
  }>;
  renames?: Array<{
    projectId: string;
    canonicalName: string;
    shortCode?: string;
  }>;
  fissions?: Array<{
    parentProjectId: string;
    childProjectIds: string[];
    rationale: string;
  }>;
}

export interface DisambiguationResult {
  clusters: DisambiguatedCluster[];
  discardedSpanIds: string[];
  arbitrations: ArbitrationItem[];
}

// ============================================================================
// 4. 生命周期状态机、指标归并与统一年度台账契约 (src/core/reconcile.ts & synthesize.ts)
// ============================================================================

export interface MonthlyProjectCell {
  month: number;
  active: boolean;
  phase?: ProjectPhase;
  allocatedDays: number;
  summaryText: string;
  sourceSpanIds: string[];
  originalCategoryId?: ITEICategoryId;
}

export interface MetricRecord {
  key: string; // 如 "指标数量"、"版本号"、"申请专利"、"编制报告"、"覆盖期刊"
  kind: 'LATEST_WINS' | 'ACCUMULATE_DEDUP';
  valueText: string;
  numericValue?: number;
  unit?: string;
  sourceSpanId: string;
  month: number;
  supersededHistory?: Array<{
    month: number;
    valueText: string;
    sourceSpanId: string;
  }>;
}

export interface CanonicalProject {
  projectId: string;
  canonicalName: string;
  shortCode?: string;
  aliases: string[];
  categoryId: ITEICategoryId;
  observedCategories: ITEICategoryId[];
  parentProjectId?: string;
  childProjectIds: string[];
  activeMonths: number[];
  startPhase: ProjectPhase;
  currentPhase: ProjectPhase;
  phaseTrajectory: Array<{ month: number; phase: ProjectPhase }>;
  hasPhaseRegression: boolean;
  totalDays: number; // 精确到 0.5 天或 0.1 天
  monthlyMatrix: Record<number, MonthlyProjectCell>;
  latestStateMetrics: MetricRecord[];
  accumulatedDeliverables: MetricRecord[];
  supersededMilestones: Array<{
    month: number;
    text: string;
    sourceSpanId: string;
  }>;
  finalMilestoneSummary: string;
  allSourceSpanIds: string[];
}

export interface CategoryLedger {
  categoryId: ITEICategoryId;
  categoryName: string;
  fullLabel: string;
  reportedDaysSum: number; // 原始月报 C 列简单相加
  itemizedDaysSum: number; // 原始月报 B 列分项提取和
  reconciledDays: number; // 经仲裁与跨类归口后的最终核定天数
  projects: CanonicalProject[];
  nonProjectDaysAdjustment: number; // 无具体项目归属的零散/幽灵核定工时补偿，确保类别工时闭环
}

export interface AttachmentImage {
  filename: string;
  mimeType: 'image/png' | 'image/jpeg';
  data: Uint8Array;
  caption?: string;
}

export interface UserMetaSupplement {
  year: number;
  employeeName: string;
  department: string;
  jobTitle: string;
  annualGoalsOverviewOverride?: string;
  categoryGoalsOverride?: Partial<Record<ITEICategoryId, string>>;
  horizontalContractCount?: number;
  horizontalRevenueWan?: number;
  selfEvaluationOverride?: string;
  effortDirectionsOverride?: string;
  suggestionsOverride?: string;
  attachments?: AttachmentImage[];
}

export type RevisionDecisionMode = 'accepted' | 'pending' | 'concise' | 'reverted' | 'custom';

export interface ProvenanceBadge {
  spanId: string;
  month: number;
  cellRef: string;
  originalCategoryId: ITEICategoryId;
  quote: string;
}

export interface RevisionSegment {
  segmentId: string;
  projectId?: string;
  categoryId: ITEICategoryId;
  titlePrefix: string; // 如 "【22超声】" 或 "[光子CT（PCCT）专题报告]：" 或 ""
  deletedEarlyText?: string; // 用于类 Word 修订红线 <del> 展示的早期被覆盖中间态表述
  insertedFinalText: string; // 年度终态合成表述（<ins> 展示 & 默认清稿采用）
  conciseFinalText: string; // 精简一句话版（供用户在预览栏一键切换详略）
  rawConcatFallbackText: string; // 原始月报按月拼接兜底文本（供“回退原始表述”使用）
  mode: RevisionDecisionMode;
  customText?: string;
  provenance: ProvenanceBadge[];
  aliasesMerged: string[];
  phaseBadge: string; // 如 "调研设计(5月) → 系统迭代(10月)"
  rationale: string; // 右侧批注栏显示的归并/消歧/覆盖说明
}

export interface LinterFixRecord {
  original: string;
  replacement: string;
  reason: string;
}

export interface SynthesizedAssessmentDoc {
  coverYear: number;
  employeeName: string;
  department: string;
  jobTitle: string;
  // （一）年初确立的工作目标
  goalsOverview: string; // 1.全所和部门重点工作目标
  categoryGoals: Record<ITEICategoryId, string>; // 2.部门各项工作目标（1~7类，空类留空字符串）
  // （二）述职报告
  reportOverviewIntro: string; // 1.总体概述 首段（含精确总工时）
  reportOverviewPillars: string; // 1.总体概述 次段（全年重点完成：1）...；2）...）
  flagshipSupportAchievements: string; // 2.标志性工作成果说明 - （1）支撑类：
  flagshipTechAchievements: string; // 2.标志性工作成果说明 - （2）技术类：
  categoryExecutionIntro: Partial<Record<ITEICategoryId, string>>; // 3.工作执行情况 各类别导语（如纵向课题项数汇总、横向合同收入汇总）
  categorySegments: Record<ITEICategoryId, RevisionSegment[]>; // 3.工作执行情况 各项目修订段
  // （三）自我评价及努力方向 & （四）意见建议
  selfEvaluation: string;
  effortDirections: string;
  suggestions: string;
  lintFixesApplied: LinterFixRecord[];
}

export interface LlmSynthesisPatch {
  goalsOverview?: string;
  reportOverviewIntro?: string;
  reportOverviewPillars?: string;
  flagshipSupportAchievements?: string;
  flagshipTechAchievements?: string;
  selfEvaluation?: string;
  effortDirections?: string;
  suggestions?: string;
  projectRewrites?: Record<
    string,
    {
      insertedFinalText: string;
      conciseFinalText?: string;
      deletedEarlyText?: string;
      rationale?: string;
    }
  >;
}

export interface CanonicalAnnualLedger {
  meta: UserMetaSupplement;
  coveredMonths: number[];
  missingMonths: number[];
  totalAnnualDays: number; // 严格恒等于 sum(categories[1..8].reconciledDays)
  categories: Record<ITEICategoryId, CategoryLedger>;
  projects: CanonicalProject[];
  arbitrations: ArbitrationItem[];
  anomalies: IngestionAnomaly[];
  ipRecords: SheetIpRow[];
  projectSheetRecords: SheetProjectRow[];
  document: SynthesizedAssessmentDoc;
}

/**
 * 根据用户当前在预览台选择的 RevisionSegment.mode 解析该段落最终生效文本
 */
export function resolveActiveSegmentText(seg: RevisionSegment): string {
  switch (seg.mode) {
    case 'custom':
      return (seg.customText ?? seg.insertedFinalText).trim();
    case 'concise':
      return seg.conciseFinalText.trim();
    case 'reverted':
      return seg.rawConcatFallbackText.trim();
    case 'accepted':
    case 'pending':
    default:
      return seg.insertedFinalText.trim();
  }
}

// ============================================================================
// 5. Worker API 通信契约 (worker/src/*)
// ============================================================================

export interface WorkerDisambiguateRequest {
  year: number;
  clusters: Array<{
    projectId: string;
    canonicalName: string;
    primaryCategoryId: ITEICategoryId;
    aliases: string[];
    sampleTexts: string[];
    months: number[];
  }>;
}

export interface WorkerSynthesizeRequest {
  year: number;
  employeeName: string;
  department: string;
  totalAnnualDays: number;
  categories: Array<{
    categoryId: ITEICategoryId;
    categoryName: string;
    reconciledDays: number;
    projects: Array<{
      projectId: string;
      canonicalName: string;
      shortCode?: string;
      activeMonths: number[];
      startPhase: ProjectPhase;
      currentPhase: ProjectPhase;
      totalDays: number;
      monthlySummaries: Array<{ month: number; text: string }>;
    }>;
  }>;
}

// ============================================================================
// 6. 双模会话状态机、源清单、版本与身份门禁契约 (Batch 1 SSOT)
// ============================================================================

export const SUMMARY_YEARS = [2024, 2025, 2026, 2027] as const;
export type SummaryYear = (typeof SUMMARY_YEARS)[number];
export type YearKey = `year:${SummaryYear}`;

export type LockedTrackMode = 'quick' | 'advanced';
export type QuickWizardStep = 1 | 2 | 3 | 4 | 5;
export type AdvancedPipelineStep = 2 | 3 | 4;

export type YearSessionState =
  | { status: 'uploading' }
  | { status: 'quickLocked'; step: QuickWizardStep }
  | { status: 'quickResult'; finalizedRevision: number }
  | { status: 'advancedLocked'; step: 2 | 3 }
  | { status: 'advancedLocked'; step: 4; finalizedRevision: number }
  | { status: 'recoveryRequired'; previousMode: LockedTrackMode | null; reason: string };

export interface SourceMonthManifestEntry {
  month: number;
  filename: string;
  fileHash: string;
  sheetName?: string;
  confirmedMonth: number;
  monthSource: MonthInferenceSource;
  sourceEmployeeName: string;
  sourceYear: number;
  yearSource?: YearInferenceSource;
}

export interface SourceManifest {
  year: SummaryYear;
  yearKey: YearKey;
  sourceEmployeeName: string;
  entriesByMonth: Partial<Record<number, SourceMonthManifestEntry>>;
  manifestHash: string;
}

export type RoleFocusOption = 'balanced' | 'research' | 'support_std' | 'platform_mgmt';
export type ProseVerbosityOption = 'full_preserve' | 'phase_summary' | 'concise_exec';
export type PptDensityOption = 'comprehensive' | 'briefing';
export type SelfEvalTagOption =
  | 'duty_owner'
  | 'quality_secrecy'
  | 'cross_team'
  | 'deep_innovation';

export const NEXT_YEAR_MOTTOS = [
  '稳中求进　创新发展　互补协同　守牢底线',
  '锚定主业　攻坚克难　夯实底座　提质增效',
  '强化支撑　深耕科研　协同创新　行稳致远',
] as const;

export type NextYearMotto = (typeof NEXT_YEAR_MOTTOS)[number];

export const DEFAULT_NEXT_YEAR_MOTTO: NextYearMotto = NEXT_YEAR_MOTTOS[0];

export interface PptDisplayOptions {
  pptDensity: PptDensityOption;
  nextYearMotto: NextYearMotto;
}

export interface QuickPresetSelections {
  jobTitleOverride?: string;
  roleFocus: RoleFocusOption;
  proseVerbosity: ProseVerbosityOption;
  pptDensity: PptDensityOption;
  flagshipProjectIds: string[];
  selfEvalTags: SelfEvalTagOption[];
  nextYearMotto: NextYearMotto;
}

export interface OrphanedDraftReference {
  id: string;
  spanSignature: string;
  anchorSpanIds: string[];
  originalProjectName: string;
  months: number[];
  customText: string;
  createdAtRevision: number;
}

export interface PartitionRevisionMeta {
  sessionEpoch: number;
  revision: number;
  documentRevision: number;
  optionsRevision: number;
  engineVersion: string;
  templateVersion: string;
  generatedDate: string;
}

export type AuthLifecycleStatus =
  | 'checking'
  | 'authenticated'
  | 'unauthorized'
  | 'account_disabled'
  | 'forbidden_role'
  | 'service_unavailable'
  | 'logged_out';

export interface SessionFenceSnapshot {
  sessionToken: number;
  accountScope: string | null;
  dbInstanceId: string | null;
  yearKey: YearKey;
  sessionEpoch: number;
  workspaceEpoch: number;
  documentRevision?: number;
  optionsRevision?: number;
}
