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

/** 非负安全整数工时单位：1 天 === 100 CentiDays */
export type CentiDays = number;

/** 年度会话内稳定的来源条目键 */
export type SourceSpanId = string;

export type MonthInferenceSource =
  | 'sheet_period'
  | 'sheet_aux'
  | 'filename'
  | 'slot'
  | 'unassigned'
  | 'fallback';

export type YearInferenceSource = 'sheet_period' | 'sheet_aux' | 'filename' | 'fallback';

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
  fileHash?: string; // 原始工作簿 SHA-256 哈希
  rawCellText?: string; // 未去表头、未去工时标记的原格完整字符串（LF 换行规范化）
  rawStart?: number; // 相对于 rawCellText 的 UTF-16 半开区间起点 [rawStart, rawEnd)
  rawEnd?: number; // 相对于 rawCellText 的 UTF-16 半开区间终点 [rawStart, rawEnd)
  rawItemizedText?: string | null; // 原始提取到的工时后缀文本
  itemizedCentiDays?: CentiDays | null; // 分项整数工时（百分之一天），未标则为 null
  categoryCellCentiDays?: CentiDays; // 对应 C 列账面小计整数工时（百分之一天）
  relatedPlanCellRef?: string; // 关联计划区单元格坐标，例如 B3 对应 B13
  sourceFile?: string; // 原始文件名
  rowNumber?: number; // 原始 Excel 行号（R3..R10 为 3..10）
  cColCellRef?: string; // 原始 C 列工时单元格坐标（例如 "C8"）
  rawAValue?: string; // 原始 A 列单元格文本
}

export interface SourceSpanRecord {
  spanId: SourceSpanId;
  fileHash: string;
  filename: string;
  sheetName: string;
  confirmedMonth: number; // 1..12；待指派状态为 0
  monthSource: MonthInferenceSource;
  section: 'actual' | 'plan';
  originalCategoryId: ITEICategoryId;
  cellRef: string;
  cColCellRef: string;
  relatedPlanCellRef?: string;
  itemIndex: number;
  rawCellText: string;
  rawStart: number;
  rawEnd: number;
  rawText: string;
  cleanedText: string;
  extractedTitleHint?: string;
  rawBookCellText: string;
  bookCellCentiDays: CentiDays;
  itemizedCentiDays: CentiDays | null;
  isTruncatedFragment: boolean;
  rowNumber?: number;
  rawAValue?: string;
}

export interface SourceSpanIndex {
  spansById: Record<SourceSpanId, SourceSpanRecord>;
  orderedActualSpanIds: SourceSpanId[];
  orderedPlanSpanIds: SourceSpanId[];
}

export type ClauseOriginKind = 'raw' | 'synthesized' | 'manual';

export interface ClauseSourceAnchor {
  spanId: SourceSpanId;
  rawStart: number;
  rawEnd: number;
}

export interface ClauseProvenance {
  clauseId: string;
  originKind: ClauseOriginKind;
  clauseText: string;
  bodyStart?: number;
  bodyEnd?: number;
  sourceSpanIds: SourceSpanId[];
  anchors: ClauseSourceAnchor[];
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
  | 'DUPLICATE_MONTH_OVERRIDDEN' // 同月份重复上传已按后者覆盖
  | 'UNASSIGNED_MONTH' // 批量导入无法从表头或文件名判定唯一月份，进入待指派状态
  | 'CONFLICTING_SHEET_PERIOD' // 表内存在互相矛盾的周期月份强证据，进入待指派状态
  | 'MONTH_SLOT_DISCREPANCY' // 单月人工指派月份与表内周期或文件名月份存在差异提示
  | 'INVALID_WORKDAY_VALUE'; // 单元格或分项存在负工时、非法数字或越界工时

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
  cellCentiDays?: CentiDays;
  itemizedSumCentiDays?: CentiDays;
  recommendedCentiDays?: CentiDays;
}

export interface MonthlyReportParsed {
  month: number; // 1..12；若未识别待指派则为 0
  yearHint: number;
  filename: string;
  employeeName: string;
  department?: string;
  periodText: string;
  monthSource?: MonthInferenceSource;
  yearSource?: YearInferenceSource;
  isMonthUnassigned?: boolean;
  inferredSheetMonth?: number | null;
  inferredFilenameMonth?: number | null;
  slotDiscrepancyNote?: string;
  fileHash?: string;
  sheetName?: string;
  displayName?: string;
  rawCellsByRef?: Record<string, string>;
  categoryActualDays: Record<ITEICategoryId, number>; // C3:C10 账面值
  categoryItemizedSumDays: Record<ITEICategoryId, number | null>; // B3:B10 分项提取和（无任何分项标记则为 null）
  categoryActualCentiDays?: Record<ITEICategoryId, CentiDays>;
  categoryItemizedSumCentiDays?: Record<ITEICategoryId, CentiDays | null>;
  reportedTotalDays: number; // C11 读取值
  computedCategorySumDays: number; // sum(C3:C10)
  reportedTotalCentiDays?: CentiDays;
  computedCategorySumCentiDays?: CentiDays;
  hasFormulaOnTotal: boolean;
  actualItems: RawWorkItem[];
  planItems: RawWorkItem[];
  projectRows: SheetProjectRow[];
  ipRows: SheetIpRow[];
  anomalies: IngestionAnomaly[];
}

export type IsolatedUploadReason =
  | 'oversized'
  | 'corrupted'
  | 'cross_year'
  | 'invalid_workday';

export interface IsolatedUploadRecord {
  filename: string;
  fileHash?: string;
  reason: IsolatedUploadReason;
  message: string;
  detectedEmployeeName?: string;
  detectedYear?: number;
}

export interface IngestionBundle {
  year: number;
  employeeName: string;
  department?: string;
  coveredMonths: number[];
  missingMonths: number[];
  reports: MonthlyReportParsed[]; // 按 month 升序排列（仅含 1..12 已确认月份）
  unassignedReports?: MonthlyReportParsed[]; // 待指派月份文件，不占 1 月
  isolatedFiles?: IsolatedUploadRecord[]; // 已隔离的跨人、跨年、损坏、超限文件
  duplicateFilenames?: string[]; // 按原始字节 SHA-256 去重跳过的重复文件名
  sourceManifest?: SourceManifest;
  sourceSpanIndex?: SourceSpanIndex;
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
    canonicalCode: string; // 如 "25传感"、"高温压力传感器测评报告"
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
  mergeTitle?: string;
  shortCode?: string; // 纵向课题简称（如“25传感”）或系统英文代号（如“MDES”）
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

export type IdentityScopeSuffix = '系统' | '平台' | '研究' | '标准';

export interface IdentitySlots {
  normalizedTitle: string; // 仅在名称副本上执行 NFKC、大小写、空格、连接符和括号规范化
  strippedStem: string; // 去除已识别立项年份与辅助后缀（项目/课题/专项）的核心词干
  scopeSuffix?: IdentityScopeSuffix; // 保留“系统/平台/研究/标准”业务范围后缀
  projectYears: string[]; // 立项年份（如 ["23"]），须有标题位置或附表证据，排除量词/日期/代号尾数
  topicNumbers: string[]; // 课题号/任务号（如 ["课题7"] vs ["课题8"]）
  standardCodes: string[]; // 标准号或书名号标准标识（如 ["YY/T0310-2025", "STD:便携式一体化生命支持系统技术要求"]）
  modelSpecs: string[]; // 型号/规格参数（如 ["120kv"] vs ["125kv"]）
  phaseStages: string[]; // 期次/阶段标识（如 ["一期"] vs ["二期"]）
  prototypeKind?: 'prototype' | 'subsystem';
  prototypeStem?: string;
  distinctiveEnglishCodes: string[]; // 有区分度的英文代号（排除 PPT/PDF/WORD/EXCEL/OA 等通用词）
  isProperName: boolean; // 是否具备明确专名证据（无专名的日常散活每条独立保留）
}

export type ProperNameCandidateMatchKind =
  | 'exact_normalized_proper_name'
  | 'year_anchor_completion'
  | 'domain_family_alias'
  | 'plan_bridge'
  | 'edit_distance_proper_name'
  | 'english_code_alias';

export interface ProperNameMergeCandidate {
  candidateId: string;
  entityIds: string[]; // 建议合并的初始实体 ID 列表（按确定性顺序排列）
  memberSpanIds: SourceSpanId[]; // 去重排序后的实际来源 spanId 并集
  planBridgeSpanIds: SourceSpanId[]; // 仅作跨月桥接佐证的计划区 spanId（不计工时）
  leftLabel: string;
  rightLabel: string;
  recommendedCanonicalName: string;
  recommendedShortCode?: string;
  recommendedCategoryId: ITEICategoryId;
  observedCategories: ITEICategoryId[];
  confidence: number;
  highConfidencePrecheck: boolean; // 仅唯一锚点、词干一致且零冲突时为 true（供快速模式第3步默认预勾选）
  isAmbiguousCompetingAnchor: boolean; // 如无年份名称同时命中 23 与 24 两个互斥年份锚点
  competingCandidateIds: string[]; // 互斥候选 ID（不可同时勾选或批量采纳）
  matchKinds: ProperNameCandidateMatchKind[];
  rationale: string;
  conflictReasons: string[];
  evidenceQuotes: string[];
}

export interface DisambiguationResult {
  clusters: DisambiguatedCluster[];
  discardedSpanIds: string[];
  arbitrations: ArbitrationItem[];
  /** 未采纳疑似异写前的初始实体簇（仅明确相同且无冲突的专名归集，散活逐条独立） */
  baseClusters?: DisambiguatedCluster[];
  /** `detectNearDuplicateProperNames` 输出的候选合并关系 */
  mergeCandidates?: ProperNameMergeCandidate[];
  /** 按 spanId 索引的 IdentitySlots 诊断信息 */
  identitySlotsBySpanId?: Record<SourceSpanId, IdentitySlots>;
}

// ============================================================================
// 3b. 单权威实体分区与人工合拆归口契约 (src/core/entityPartition.ts)
// ============================================================================

export type ManualDecisionOrigin =
  | 'initial'
  | 'candidate_adopted'
  | 'manual_merge'
  | 'manual_unmerge';

export interface AppliedCandidateSnapshot {
  candidateId: string;
  resultingEntityId: string;
  adoptedMemberSpanIds: SourceSpanId[];
  previousEntities: EntityRecord[];
}

export interface EntityRecord {
  entityId: string;
  memberSpanIds: SourceSpanId[];
  canonicalName: string;
  mergeTitle?: string;
  shortCode?: string;
  aliases: string[];
  categoryId: ITEICategoryId;
  observedCategories: ITEICategoryId[];
  planBridgeSpanIds: SourceSpanId[];
  parentEntityId?: string;
  childEntityIds: string[];
  confidence: number;
  origin: ManualDecisionOrigin;
  isProperName?: boolean;
  manualNameLocked?: boolean;
  manualCategoryLocked?: boolean;
  adoptedCandidateId?: string;
  rationale: string;
}

export interface EntityPartitionState {
  entitiesById: Record<string, EntityRecord>;
  orderedEntityIds: string[];
  discardedSpanIds: SourceSpanId[];
  /** 已明确拆散或拒绝合并的禁止自动重并边（格式："spanA::spanB"，按字典序排序） */
  cannotLinkPairs: string[];
  /** 按精确 spanSignature 记录的人工归口锁定（严格优先于旧 CATEGORY_DRIFT） */
  manualCategoryBySpanSignature: Record<string, ITEICategoryId>;
  /** 按精确 spanSignature 记录的人工命名锁定 */
  manualNameBySpanSignature: Record<string, { canonicalName: string; shortCode?: string }>;
  /** 用户已显式拒绝/撤回的候选 ID */
  rejectedCandidateIds: string[];
  /** 已采纳建议合并前的快照，用于安全撤回与成员差异检测 */
  appliedCandidateSnapshots: Record<string, AppliedCandidateSnapshot>;
}

// ============================================================================
// 4. 生命周期状态机、指标归并与统一年度台账契约 (src/core/reconcile.ts & synthesize.ts)
// ============================================================================

export interface MonthlyProjectCell {
  month: number;
  active: boolean;
  phase?: ProjectPhase;
  allocatedDays: number;
  allocatedCentiDays?: CentiDays;
  summaryText: string;
  sourceSpanIds: string[];
  originalCategoryId?: ITEICategoryId;
  originalCategoryIds?: ITEICategoryId[];
  originalCategoryBySpanId?: Record<SourceSpanId, ITEICategoryId>;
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
  mergeTitle?: string;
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
  totalDays: number; // 由 totalCentiDays / 100 精确换算（保留最多两位小数）
  totalCentiDays?: CentiDays; // 非负整数百分之一天，严格恒等于 12 个月矩阵之和与成员条目分摊之和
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
  reportedCentiDaysSum?: CentiDays;
  itemizedCentiDaysSum?: CentiDays;
  reconciledCentiDays?: CentiDays;
  projects: CanonicalProject[];
  nonProjectDaysAdjustment: number; // 无具体项目归属的零散/幽灵核定工时补偿，确保类别工时闭环
  nonProjectAdjustmentCentiDays?: CentiDays;
  sharePermille?: number; // 0..1000 Hamilton 最大余数千分比（totalAnnualCentiDays === 0 时为 undefined）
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

export type SegmentRoleKind = 'project' | 'scattered_item' | 'category_adjustment' | 'category_intro';

export interface PersistedSegmentOverrideRecord {
  storageKey: string;
  accountScope: string;
  yearKey: YearKey;
  sessionEpoch: number;
  role: SegmentRoleKind;
  categoryId?: ITEICategoryId;
  spanSignature: string;
  anchorSpanIds: SourceSpanId[];
  originalProjectName: string;
  months: number[];
  customText: string;
  updatedAtRevision: number;
}

export interface RevisionSegment {
  segmentId: string;
  projectId?: string;
  categoryId: ITEICategoryId;
  role?: SegmentRoleKind;
  spanSignature?: string; // 唯一实际来源 spanId 排序后的无歧义长度前缀签名
  listIndexLabel?: string; // 散活分条序号，如 "（1）"、"（2）"
  titlePrefix: string; // 如 "【25传感】" 或 "[高温压力传感器测评报告]：" 或 ""
  deletedEarlyText?: string; // 用于早期被覆盖中间态对照说明
  insertedFinalText: string; // 默认自动合成正文（full_preserve / phase_summary / concise_exec）
  conciseFinalText: string; // 精简结论版
  rawConcatFallbackText: string; // 原始月报按月拼接参考文本
  mode: RevisionDecisionMode;
  customText?: string;
  hasCustomOverride?: boolean; // 区分主动覆盖（含主动清空 ""）与未设置覆盖
  hoursConflictWarning?: string; // 手改正文内数字与最新核定工时不一致时的内联提示（不擅改手改原稿）
  clauses?: ClauseProvenance[]; // 按正文顺序排列的精确分句溯源列表
  provenance: ProvenanceBadge[];
  aliasesMerged: string[];
  phaseBadge: string; // 如 "调研设计(5月) → 系统迭代(10月)"
  rationale: string; // 归并/消歧/覆盖说明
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
  totalAnnualCentiDays?: CentiDays; // 严格恒等于 sum(categories[1..8].reconciledCentiDays)
  allocatedCentiDaysBySpanId?: Record<SourceSpanId, CentiDays>;
  sourceSpanIndex?: SourceSpanIndex;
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
      if (seg.hasCustomOverride || seg.customText !== undefined) {
        return (seg.customText ?? '').trim();
      }
      return seg.insertedFinalText.trim();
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

export interface FinalizedSegmentSnapshot {
  segmentId: string;
  entityId?: string;
  categoryId: ITEICategoryId;
  role: SegmentRoleKind;
  spanSignature: string;
  listIndexLabel?: string;
  titlePrefix: string;
  resolvedBodyText: string;
  renderedFullText: string;
  isCustomOverridden: boolean;
  hoursConflictWarning?: string;
  reconciledCentiDays: CentiDays;
  activeMonths: number[];
  startPhase?: ProjectPhase;
  currentPhase?: ProjectPhase;
  clauses: ClauseProvenance[];
  sourceSpanIds: SourceSpanId[];
}

export interface FinalizedCategoryBlock {
  categoryId: ITEICategoryId;
  categoryName: string;
  fullLabel: string;
  reconciledCentiDays: CentiDays;
  nonProjectAdjustmentCentiDays: CentiDays;
  sharePermille?: number;
  validItemCount: number;
  introText?: string;
  segments: FinalizedSegmentSnapshot[];
}

export interface FinalizedDocument {
  documentRevision: number;
  accountScope: string;
  yearKey: YearKey;
  sessionEpoch: number;
  sourceManifestHash: string | null;
  coverYear: number;
  employeeName: string;
  department: string;
  jobTitle: string;
  coveredMonths: number[];
  missingMonths: number[];
  totalAnnualCentiDays: CentiDays;
  goalsOverview: string;
  categoryGoals: Record<ITEICategoryId, string>;
  reportOverviewIntro: string;
  reportOverviewPillars: string;
  flagshipProjectIds: string[];
  flagshipSupportAchievements: string;
  flagshipTechAchievements: string;
  categoryExecutionIntro: Partial<Record<ITEICategoryId, string>>;
  categories: Record<ITEICategoryId, FinalizedCategoryBlock>;
  orderedCategoryBlocks: FinalizedCategoryBlock[];
  selfEvaluation: string;
  effortDirections: string;
  suggestions: string;
  nextYearMotto: NextYearMotto | '';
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
  sourceDepartment?: string;
  sourceYear: number;
  yearSource?: YearInferenceSource;
  rawPeriodText?: string;
  rawEmployeeCellText?: string;
  inferredSheetMonth?: number | null;
  inferredFilenameMonth?: number | null;
  slotDiscrepancyNote?: string;
  rawCellsByRef?: Record<string, string>;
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

// ============================================================================
// 7. 同源幻灯片编译模型契约 (Batch 4 SSOT — src/core/slideDeckModel.ts)
// ============================================================================

export const SLIDE_WIDTH_EMU = 12_192_000;
export const SLIDE_HEIGHT_EMU = 6_858_000;
export const SLIDE_WIDTH_PT = 960;
export const SLIDE_HEIGHT_PT = 540;
export const SLIDE_WIDTH_IN = 13.333333333333334;
export const SLIDE_HEIGHT_IN = 7.5;

/** 重点业务页右下纯白禁入区（英寸，原点左上角，§4.7 L285） */
export const BUSINESS_RESERVED_WHITE_ZONE = {
  xIn: 6.9,
  yIn: 4.36,
  wIn: 5.9,
  hIn: 2.3,
} as const;

/** 重点业务页左下亮点框（英寸，§4.7 L285） */
export const BUSINESS_HIGHLIGHT_BOX = {
  xIn: 0.52,
  yIn: 4.36,
  wIn: 6.14,
  hIn: 2.3,
} as const;

export const PPT_BRAND_COLORS = {
  navy: '044470',
  tableHeader: '004D7B',
  tocAccent: '1557AE',
  skyLine: '0186D1',
  focalRed: 'C00000',
  outputOrange: 'C55A11',
  outputAmber: 'ED7D31',
  ink: '1D2939',
  muted: '475467',
  subtle: '667085',
  border: 'D0D7DE',
  surface: 'FFFFFF',
  surfaceAlt: 'F4F7FA',
  summaryCardBg: 'F2F4F7',
} as const;

export type SlidePageType =
  | 'cover'
  | 'toc'
  | 'overview'
  | 'section_divider'
  | 'business_detail'
  | 'summary';

export interface SlideBoxRectIn {
  xIn: number;
  yIn: number;
  wIn: number;
  hIn: number;
}

export interface SlideTextBlockSpec {
  blockId: string;
  role:
    | 'title'
    | 'subtitle'
    | 'meta'
    | 'header_title'
    | 'conclusion'
    | 'highlight'
    | 'body'
    | 'toc_item'
    | 'summary_eval'
    | 'summary_direction'
    | 'motto'
    | 'footer'
    | 'page_number'
    | 'badge';
  text: string;
  /** 显式换行后的各行文本（预览与导出均按此逐行渲染，禁止二次分页） */
  lines: string[];
  rect: SlideBoxRectIn;
  fontPt: number;
  lineHeightPt: number;
  bold?: boolean;
  colorHex: string;
  align?: 'left' | 'center' | 'right';
  valign?: 'top' | 'middle' | 'bottom';
  fillHex?: string;
  borderHex?: string;
  borderPt?: number;
  /** 关联来源定稿段落 ID 与原始字符区间 */
  sourceSegmentId?: string;
  sourceRange?: { start: number; end: number };
}

export interface SlideTableCellSpec {
  text: string;
  lines: string[];
  fontPt: number;
  lineHeightPt: number;
  bold?: boolean;
  colorHex: string;
  fillHex?: string;
  align: 'left' | 'center' | 'right';
  valign?: 'top' | 'middle' | 'bottom';
  sourceSegmentId?: string;
  sourceClauseIds?: string[];
  sourceRange?: { start: number; end: number };
  isContinuation?: boolean;
}

export interface SlideTableRowSpec {
  rowId: string;
  rowHeightIn: number;
  isHeader?: boolean;
  isContinuation?: boolean;
  sourceSegmentId?: string;
  cells: SlideTableCellSpec[];
}

export interface SlideTableSpec {
  tableId: string;
  rect: SlideBoxRectIn;
  colWidthsIn: number[];
  borderHex: string;
  borderPt: number;
  paddingXIn: number;
  paddingYIn: number;
  rows: SlideTableRowSpec[];
}

export interface SlideContentRangeRecord {
  segmentId: string;
  categoryId: ITEICategoryId;
  start: number;
  end: number;
  totalLength: number;
  isContinuation: boolean;
}

export interface SlideSpec {
  slideId: string;
  slideNumber: number; // 1-based
  pageType: SlidePageType;
  sectionCode?: string;
  sectionTitle: string;
  categoryId?: ITEICategoryId;
  isContinuationPage?: boolean;
  continuationIndex?: number;
  continuationTotal?: number;
  useCoverBackground: boolean;
  /** 本页显式声明的右下纯白禁入区（重点业务页必填） */
  reservedWhiteZone?: SlideBoxRectIn;
  textBlocks: SlideTextBlockSpec[];
  tables: SlideTableSpec[];
  /** 水平/垂直装饰线（仅线框，禁止图表与配图） */
  lines: Array<{
    lineId: string;
    rect: SlideBoxRectIn;
    colorHex: string;
  }>;
  contentRanges: SlideContentRangeRecord[];
}

export interface SlideDeckScopeSummary {
  density: PptDensityOption;
  nextYearMotto: NextYearMotto;
  includedCategoryIds: ITEICategoryId[];
  skippedZeroCategoryIds: ITEICategoryId[];
  includedSegmentIds: string[];
  selectedClauseIdsBySegment: Record<string, string[]>;
  summaryNote: string;
}

export interface SlideDeckCompiled {
  documentRevision: number;
  optionsRevision: number;
  density: PptDensityOption;
  nextYearMotto: NextYearMotto;
  widthEmu: number;
  heightEmu: number;
  widthPt: number;
  heightPt: number;
  widthIn: number;
  heightIn: number;
  totalSlides: number;
  slides: SlideSpec[];
  scope: SlideDeckScopeSummary;
  capacityWarnings: string[];
}
