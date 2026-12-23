import {
  ITEI_CATEGORY_MAP,
  type ArbitrationItem,
  type ArbitrationOption,
  type DisambiguatedCluster,
  type DisambiguationResult,
  type ITEICategoryId,
  type IdentityScopeSuffix,
  type IdentitySlots,
  type IngestionAnomaly,
  type IngestionBundle,
  type LlmDisambiguationPatch,
  type PriorDocxBaseline,
  type ProperNameCandidateMatchKind,
  type ProperNameMergeCandidate,
  type RawWorkItem,
  type SourceSpanId,
} from './contract';
import {
  centiDaysToDays,
  formatCentiDays,
  resolveCentiDaysFromNumberOrCenti,
} from './workdays';

// ============================================================================
// 1. 领域词干族（Domain Stem Families）与显式代码规范定义
// ============================================================================

interface DomainFamilyRule {
  familyKey: string;
  canonicalName: string;
  shortCode?: string;
  confidence: number;
  isPrototypeParent?: boolean;
  fissionDomainGroup?: string;
  matches: (info: ExtractedItemFeatures) => boolean;
}

interface ExtractedItemFeatures {
  item: RawWorkItem;
  leadTitle: string;
  normalizedLead: string;
  normalizedBody: string;
  explicitCodes: string[];
  guillemetTitles: string[];
  englishTokens: string[];
  titleGrams: string[];
  allTokens: string[];
}

const ACTION_PREFIX_RE =
  /^(?:继续推进|持续推进|继续完善|持续完善|持续迭代|继续开发部署|继续开发|持续维护|协助[\u4e00-\u9fa5、]{2,8}(?:等)?完成|协助[\u4e00-\u9fa5、]{2,8}(?:查询|开展)?|配合[\u4e00-\u9fa5、]{2,8}完成|推进|完善|完成|开展|开发|修改|梳理|跟进|汇总|集中推进|启动)\s*/u;

const LIST_PREFIX_RE = /^(?:[(（]\d+[)）]|\d+[.、)）]|[①②③④⑤⑥⑦⑧⑨⑩]|[-*•])\s*/u;
const TRAILING_DAYS_RE =
  /(?:\s*[-—–]\s*\d+(?:\.\d+)?|\s*[（(]\s*\d+(?:\.\d+)?\s*天\s*[)）])\s*[；;。，,]*\s*$/u;

// 紧跟在两位数字后的中文量词/时间词后缀（防止“22个产品”、“22类”、“20余项”被误判为纵向课题年份简称）
const MEASURE_OR_DATE_CHAR_RE = /^[个项类条份篇张幅本家名位次轮天月年日余多种套台度章版]/u;

const STOPWORDS = new Set([
  '完成',
  '推进',
  '继续',
  '持续',
  '开展',
  '工作',
  '配合',
  '协助',
  '进行',
  '相关',
  '材料',
  '报告',
  '整理',
  '编写',
  '撰写',
  '修改',
  '讨论',
  '分析',
  '梳理',
  '功能',
  '开发',
  '方案',
  '部分',
  '阶段',
  '初步',
  '目前',
  '以及',
  '包括',
  '围绕',
  '结合',
  '基于',
  '形成',
  '准备',
  '进一步',
  '后续',
  '事项',
  '内容',
  '要求',
  '流程',
  '实现',
  '优化',
  '研究',
  '项目',
  '系统',
  '软件',
  '平台',
  '工具',
]);

const KNOWN_ENGLISH_CODES: Array<{ pattern: RegExp; canonical: string }> = [
  { pattern: /\bMDES\b/i, canonical: 'MDES' },
  { pattern: /\bITEI[\s_-]*Research\b/i, canonical: 'ITEIResearch' },
  { pattern: /\bITEI[\s_-]*Whisper\b/i, canonical: 'ITEIWhisper' },
  { pattern: /\bITEI[\s_-]*Draw\b/i, canonical: 'ITEIDraw' },
  { pattern: /\bITEI[\s_-]*Canvas\b/i, canonical: 'ITEICanvas' },
  { pattern: /\bITEI[\s_-]*Nav\b/i, canonical: 'ITEINav' },
  { pattern: /\bITEI[\s_-]*PPT\b/i, canonical: 'ITEIPPT' },
  { pattern: /\bAI[\s_-]*PPT\b/i, canonical: 'AIPPT' },
  { pattern: /\b(?:TRL|MRL)(?:\s*[/／&]\s*(?:TRL|MRL))?\b/i, canonical: 'TRL/MRL' },
  { pattern: /\bPCCT\b/i, canonical: 'PCCT' },
  { pattern: /\bSWG[\s_-]*26\b/i, canonical: 'SWG26' },
  { pattern: /\bNQI\b/i, canonical: 'NQI' },
];

const QUANTITY_OR_DATE_TAIL_RE =
  /^(?:[个项类条份篇张幅本家名位次轮天周月年日号点时分秒余多半双百千万亿种套台度章版页节步层批组款件座栋辆艘架颗支根块片只]|[A-Za-z%])/u;

const GENERIC_ENGLISH_STOPWORDS = new Set([
  'ppt',
  'pptx',
  'pdf',
  'word',
  'doc',
  'docx',
  'excel',
  'xls',
  'xlsx',
  'csv',
  'oa',
  'ai',
  'llm',
  'ocr',
  'json',
  'xml',
  'html',
  'css',
  'http',
  'https',
  'ssl',
  'tls',
  'ssh',
  'url',
  'api',
  'sdk',
  'web',
  'app',
  'ui',
  'ux',
  'latex',
  'demo',
  'mvp',
  'poc',
  'agent',
  'mems',
  'icu',
  'ieee',
  'wos',
  'sci',
  'ei',
  'cnki',
  'wind',
  'un',
  'comtrade',
  'top100',
  'modbus',
  'prototype',
  'fpga',
  'asic',
  'cmos',
  'ccd',
  'mri',
  'pet',
  'pcb',
  'cad',
  'cae',
  'eda',
  'slam',
  'ros',
  'lidar',
  'radar',
  'gnss',
  'gps',
  'imu',
  'adc',
  'dac',
  'dsp',
  'arm',
  'mcu',
  'plc',
  'scada',
  'stm32',
  'python',
  'matlab',
  'labview',
  'comsol',
  'ansys',
  'abaqus',
  'solidworks',
  'autocad',
  'docker',
  'linux',
  'ubuntu',
  'windows',
  'mysql',
  'postgres',
  'postgresql',
  'redis',
  'mongodb',
  'sqlite',
  'git',
  'github',
  'gitlab',
  'cicd',
  'gpu',
  'cpu',
  'npu',
  'ram',
  'rom',
  'usb',
  'uart',
  'spi',
  'i2c',
  'tcp',
  'udp',
  'mqtt',
  'grpc',
  'rest',
  'jwt',
  'sso',
  'rbac',
  'ldap',
  'oauth',
  'bug',
  'test',
  'kpi',
  'okr',
  'sop',
  'erp',
  'crm',
  'hr',
  'it',
  'ict',
  'std',
  'iso',
  'iec',
  'astm',
]);

const ROUTINE_SCATTERED_ACTIVITY_RE =
  /(?:巡检(?:工作|记录|任务)?|日常维护|定期维护|设备维护|服务器维护|机房维护|系统运维|日常运维|隐患排查|安全排查|安全检查|保密检查|消防检查|消防演练|保密学习|保密教育|保密培训|安全培训|教育培训|业务学习|政治学习|耗材采购|零星采购|物资采购|盘点(?:配合|核对)?|搜集|收集|查阅|检索|报销|值班|例会|纪要|考勤|接待|用印|归档|清查|自查|保洁|卫生|年终总结|月度总结|工作总结|总结汇总|流程审批|文档整理|资料整理|会议材料|会议服务|会议保障|党建学习|培训学习|团建)$/u;

const GENERIC_OFFICE_STRIP_RE =
  /(?:pptx?|pdf|word|docx?|excel|xlsx?|oa|ai|文档|表格|材料|模板|汇报|初稿|终稿|修改|整理|制作|撰写|准备|合并|审批|流程|部门|日常|例行|定期|行政|财务|办公|会议|文献|资料|设备|实验室|机房|安全|工作|事项|事务|其他)/giu;

const DOMAIN_SYNONYM_REPLACEMENTS: Array<[RegExp, string]> = [
  [/医疗器械/g, '医疗装备'],
  [/技术就绪度/g, 'TRL'],
  [/制造成熟度/g, 'MRL'],
  [/主动健康/g, '医养康一体化'],
  [/网页|门户|官网/g, '网站'],
];

const DOMAIN_FAMILY_RULES: readonly DomainFamilyRule[] = [
  {
    familyKey: 'FAM_YIYANGKANG',
    canonicalName: '医养康一体化',
    shortCode: '医养康一体化',
    confidence: 0.94,
    matches: ({ item }) => {
      const txt = `${item.extractedTitleHint ?? ''} ${item.cleanedText}`;
      return txt.includes('医养康') || txt.includes('主动健康');
    },
  },
  {
    familyKey: 'FAM_DIGITAL_SPACE',
    canonicalName: '行动计划-课题7-数字空间',
    shortCode: '行动计划-课题7-数字空间',
    confidence: 0.93,
    matches: ({ item, leadTitle }) => {
      const nfkcLead = leadTitle.normalize('NFKC');
      for (const m of nfkcLead.matchAll(
        /(?:子课题|课题)\s*([0-9]{1,2}|[一二三四五六七八九十]{1,3})(?![0-9])/gu,
      )) {
        const num = parseChineseOrArabicPositiveInt(m[1]);
        if (num !== null && num !== 7) {
          return false;
        }
      }
      const txt = `${leadTitle} ${item.cleanedText}`;
      if (txt.includes('数字空间')) return true;
      if (
        item.categoryId === 1 &&
        (txt.includes('专项验收与数据汇交') ||
          (txt.includes('专项验收') && (txt.includes('数据汇交') || txt.includes('查新'))))
      ) {
        return true;
      }
      return false;
    },
  },
  {
    familyKey: 'FAM_SENSOR_SPECIAL_MGMT',
    canonicalName: '传感器专项管理系统',
    confidence: 0.96,
    fissionDomainGroup: 'SPECIAL_PROJECT_MGMT',
    matches: ({ leadTitle, item }) => {
      if (item.section === 'plan' && isCompoundMultiProjectPlan(item.cleanedText)) {
        return false;
      }
      return leadTitle.includes('传感器专项管理系统');
    },
  },
  {
    familyKey: 'FAM_SENSOR_EXPERT_DB',
    canonicalName: '传感器专家库系统',
    confidence: 0.96,
    fissionDomainGroup: 'SPECIAL_PROJECT_MGMT',
    matches: ({ leadTitle, item }) => {
      if (item.section === 'plan' && isCompoundMultiProjectPlan(item.cleanedText)) {
        return false;
      }
      return leadTitle.includes('传感器专家库') || leadTitle.includes('专家库系统');
    },
  },
  {
    familyKey: 'FAM_MED_SPECIAL_MGMT',
    canonicalName: '医疗装备专项管理系统',
    confidence: 0.96,
    fissionDomainGroup: 'SPECIAL_PROJECT_MGMT',
    matches: ({ leadTitle, item }) => {
      if (item.section === 'plan' && isCompoundMultiProjectPlan(item.cleanedText)) {
        return false;
      }
      return leadTitle.includes('医疗装备专项管理系统');
    },
  },
  {
    familyKey: 'FAM_SENSOR_GUIDE_SW',
    canonicalName: '重点专项指南库/传感器专项指南管理软件',
    confidence: 0.93,
    fissionDomainGroup: 'SPECIAL_PROJECT_MGMT',
    matches: ({ leadTitle, item }) => {
      const txt = `${leadTitle} ${item.cleanedText}`;
      return (
        txt.includes('重点专项指南库') ||
        txt.includes('传感器专项指南管理软件') ||
        txt.includes('传感器指南合并工具') ||
        txt.includes('传感器指南信息展示系统')
      );
    },
  },
  {
    familyKey: 'FAM_SPECIAL_MGMT_PROTOTYPE',
    canonicalName: '高质量专项管理系统原型',
    confidence: 0.95,
    isPrototypeParent: true,
    fissionDomainGroup: 'SPECIAL_PROJECT_MGMT',
    matches: ({ leadTitle, item }) => {
      const txt = `${leadTitle} ${item.cleanedText}`;
      if (
        txt.includes('传感器专项') ||
        txt.includes('医疗装备专项') ||
        txt.includes('专家库') ||
        txt.includes('指南')
      ) {
        return false;
      }
      if (txt.includes('专项管理系统原型')) return true;
      if (
        item.section === 'plan' &&
        !isCompoundMultiProjectPlan(item.cleanedText) &&
        txt.includes('专项管理系统')
      ) {
        return true;
      }
      return false;
    },
  },
  {
    familyKey: 'FAM_MDES',
    canonicalName: '医疗器械产业数据系统（MDES）',
    shortCode: 'MDES',
    confidence: 0.94,
    matches: ({ leadTitle, item, explicitCodes }) => {
      const txt = `${leadTitle} ${item.cleanedText}`;
      if (txt.includes('专项管理系统') || txt.includes('组件管理要求')) {
        return false;
      }
      if (explicitCodes.includes('MDES')) return true;
      if (txt.includes('医疗器械产业数据系统')) return true;
      if (
        txt.includes('医疗装备数据调研') ||
        txt.includes('医疗装备行业数据调研') ||
        txt.includes('医疗装备注册数据调研')
      ) {
        return true;
      }
      if (
        (txt.includes('医疗装备') || txt.includes('医疗器械')) &&
        (txt.includes('HS编码') ||
          txt.includes('进出口和注册证数据') ||
          txt.includes('进出口及注册证数据'))
      ) {
        return true;
      }
      return false;
    },
  },
  {
    familyKey: 'FAM_ITEIRESEARCH',
    canonicalName: 'AI综述与研究报告生成平台（ITEIResearch）',
    shortCode: 'ITEIResearch',
    confidence: 0.93,
    matches: ({ leadTitle, item, explicitCodes }) => {
      const txt = `${leadTitle} ${item.cleanedText}`;
      if (txt.includes('录音') && txt.includes('生图') && txt.includes('标准工作台')) {
        return false;
      }
      if (explicitCodes.includes('ITEIResearch')) return true;
      return (
        txt.includes('综述写作软件') ||
        txt.includes('研究报告生成平台') ||
        txt.includes('PDF综述生成软件') ||
        txt.includes('按关键字生成行业研究综述报告') ||
        txt.includes('行业研究综述报告') ||
        txt.includes('行业综述报告功能')
      );
    },
  },
  {
    familyKey: 'FAM_TRL_MRL',
    canonicalName: 'TRL/MRL评价系统',
    shortCode: 'TRL/MRL',
    confidence: 0.94,
    matches: ({ leadTitle, item, explicitCodes }) => {
      const txt = `${leadTitle} ${item.cleanedText}`;
      return (
        explicitCodes.includes('TRL/MRL') ||
        txt.includes('技术就绪度') ||
        txt.includes('制造成熟度') ||
        txt.includes('TRL评价') ||
        txt.includes('TRL/MRL')
      );
    },
  },
  {
    familyKey: 'FAM_MINDRAY',
    canonicalName: '迈瑞重智院项目验收',
    confidence: 0.95,
    matches: ({ item }) => item.cleanedText.includes('迈瑞重智院'),
  },
  {
    familyKey: 'FAM_ZHONGYUAN',
    canonicalName: '中元汇吉项目',
    confidence: 0.94,
    matches: ({ item }) => item.cleanedText.includes('中元汇吉'),
  },
  {
    familyKey: 'FAM_COMP_MGMT_REQ',
    canonicalName: '《医疗装备组件管理要求》标准与调研报告',
    confidence: 0.92,
    matches: ({ item }) => item.cleanedText.includes('医疗装备组件管理要求'),
  },
  {
    familyKey: 'FAM_DEPT_WEBSITE',
    canonicalName: '部门网站与信息架构设计',
    confidence: 0.88,
    matches: ({ item }) => {
      const txt = item.cleanedText;
      return (
        txt.includes('部门网站') ||
        txt.includes('部门网页') ||
        txt.includes('部门官网') ||
        txt.includes('策划平台官网') ||
        txt.includes('ITEI导航')
      );
    },
  },
  {
    familyKey: 'FAM_DENGBAO_SEC',
    canonicalName: '平台等保测评与安全运维',
    confidence: 0.86,
    matches: ({ leadTitle, item }) => {
      const txt = `${leadTitle} ${item.cleanedText}`;
      return (
        txt.includes('等保测评') ||
        txt.includes('三级等保') ||
        txt.includes('等保高危整改') ||
        (leadTitle.includes('平台安全与运维') && (txt.includes('SSL') || txt.includes('漏洞')))
      );
    },
  },
  {
    familyKey: 'FAM_STD_PPT',
    canonicalName: '标准答辩PPT模板解析与复用',
    confidence: 0.88,
    matches: ({ item }) => {
      const txt = item.cleanedText;
      if (txt.includes('组件管理要求')) return false;
      return txt.includes('标准答辩PPT') || (txt.includes('答辩PPT') && txt.includes('模板'));
    },
  },
  {
    familyKey: 'FAM_SWG26_PROGRESS',
    canonicalName: 'SWG26标准进度甘特图管理',
    shortCode: 'SWG26',
    confidence: 0.86,
    matches: ({ leadTitle, item }) => {
      const txt = item.cleanedText;
      if (txt.includes('白皮书')) return false;
      return (
        txt.includes('SWG26标准进度') ||
        leadTitle.includes('标准管理进度') ||
        (txt.includes('标准管理进度') && txt.includes('管理进度功能'))
      );
    },
  },
  {
    familyKey: 'FAM_YIZHUANG_ASSET',
    canonicalName: '亦庄基地平台资产盘点与效益化分析',
    confidence: 0.92,
    matches: ({ item }) =>
      item.cleanedText.includes('亦庄基地平台资产盘点') ||
      item.cleanedText.includes('亦庄资产盘点'),
  },
];

// ============================================================================
// 2. 文本规范化、特征抽取与 CJK Bi-gram Dice + TF-IDF 余弦相似度计算
// ============================================================================

function cleanSurfaceText(text: string): string {
  return text
    .replace(LIST_PREFIX_RE, '')
    .replace(TRAILING_DAYS_RE, '')
    .trim();
}

function isCompoundMultiProjectPlan(text: string): boolean {
  const cleaned = cleanSurfaceText(text);
  if (
    /[，,；;]\s*(?:推进|持续推进|继续推进|完善|开发|开展|跟进|启动|组织|完成|深化|加快)/u.test(
      cleaned,
    )
  ) {
    const clauses = cleaned.split(/[，,；;]/u).filter((c) => c.trim().length >= 4);
    if (
      clauses.length >= 2 &&
      clauses.every((c) =>
        /系统|数据库|平台|软件|项目|标准|课题|专项|装置|样机|工具|模块|算法|报告|白皮书|草案|试验|测试|研制|论证|设计|仿真/u.test(
          c,
        ),
      )
    ) {
      return true;
    }
  }
  const sysMentions = cleaned.match(
    /[\u4e00-\u9fa5A-Za-z0-9]{2,10}(?:管理系统|专家库|数据库|指南库|课题|专项)/gu,
  );
  if (sysMentions && new Set(sysMentions).size >= 2 && /[、及与和，,；;]/u.test(cleaned)) {
    return true;
  }
  return false;
}

function truncateCleanly(str: string, maxLen: number): string {
  if (str.length <= maxLen) return str;
  let cut = str.slice(0, maxLen);
  // 若截断点正处于连续英文/数字词元内部，则回退至该英文词元前避免产生半截缩写（如 "NQ"）
  if (/[A-Za-z0-9]$/.test(cut) && /[A-Za-z0-9]/.test(str[maxLen] ?? '')) {
    cut = cut.replace(/[A-Za-z0-9]+$/, '');
  }
  return cut.trim() || str.slice(0, maxLen).trim();
}

export function extractLeadTitle(item: RawWorkItem): string {
  if (item.extractedTitleHint && item.extractedTitleHint.trim().length >= 2) {
    return item.extractedTitleHint.trim();
  }
  const cleaned = cleanSurfaceText(item.cleanedText || item.rawText);

  const bracketMatch = cleaned.match(/^(?:【([^】]{2,28})】|\[([^\]]{2,28})\])/u);
  if (bracketMatch) {
    return (bracketMatch[1] ?? bracketMatch[2]).trim();
  }

  const colonIdx = cleaned.search(/[：:]/u);
  if (colonIdx >= 2 && colonIdx <= 32) {
    return cleaned.slice(0, colonIdx).trim();
  }

  const guillemetMatch = cleaned.match(/《([^》]{2,36})》/u);
  if (guillemetMatch) {
    return guillemetMatch[1].trim();
  }

  const firstClause = cleaned.split(/[，,；;。]/u)[0]?.trim() ?? cleaned;
  return truncateCleanly(firstClause, 36);
}

function stripActionAndNoise(title: string): string {
  return title
    .replace(LIST_PREFIX_RE, '')
    .replace(ACTION_PREFIX_RE, '')
    .replace(/[（(](?:配合|协助)[^)）]*[)）]/gu, '')
    .replace(/^[【\[《]|[】\]》]$/gu, '')
    .trim();
}

interface DynamicYearCodeContext {
  expansionMap: Map<string, string>;
  extraSynonyms: Array<[RegExp, string]>;
  familyRules: readonly DomainFamilyRule[];
}

function escapeRegExpLiteral(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function extractDelimitedYearCode(raw?: string | null): string | null {
  if (!raw) return null;
  const cleaned = stripActionAndNoise(raw.trim());
  const m = cleaned.match(/^(2[0-9])([\u4e00-\u9fa5]{2,10})$/u);
  if (!m) return null;
  if (MEASURE_OR_DATE_CHAR_RE.test(m[2])) return null;
  return `${m[1]}${m[2]}`;
}

function buildDynamicYearCodeContext(
  bundle: IngestionBundle,
  priorBaseline: PriorDocxBaseline | null | undefined,
  validActualItems: RawWorkItem[],
): DynamicYearCodeContext {
  const rawObservedCodes = new Set<string>();

  for (const rep of bundle.reports) {
    for (const row of rep.projectRows ?? []) {
      const c = extractDelimitedYearCode(row.name);
      if (c) rawObservedCodes.add(c);
    }
  }
  for (const known of priorBaseline?.knownProjectAliases ?? []) {
    const c = extractDelimitedYearCode(known.canonicalCode);
    if (c) rawObservedCodes.add(c);
  }
  for (const item of validActualItems) {
    const fromHint = extractDelimitedYearCode(item.extractedTitleHint);
    if (fromHint) rawObservedCodes.add(fromHint);
    const text = item.cleanedText || '';
    for (const m of text.matchAll(/【([^】]{2,24})】/gu)) {
      const c = extractDelimitedYearCode(m[1]);
      if (c) rawObservedCodes.add(c);
    }
    const colonHead = text.match(/^([^：:\n，,。；;]{2,14})\s*[：:]/u);
    if (colonHead) {
      const c = extractDelimitedYearCode(colonHead[1]);
      if (c) rawObservedCodes.add(c);
    }
  }

  const sortedDesc = Array.from(rawObservedCodes).sort(
    (a, b) => b.length - a.length || a.localeCompare(b),
  );
  const canonicalCodes: string[] = [];
  const expansionMap = new Map<string, string>();

  for (const code of sortedDesc) {
    const longerMatches =
      code.length >= 4 ? canonicalCodes.filter((c) => c.startsWith(code)) : [];
    if (longerMatches.length === 1) {
      expansionMap.set(code, longerMatches[0]);
    } else if (longerMatches.length === 0) {
      canonicalCodes.push(code);
    }
  }

  for (const canonical of canonicalCodes) {
    const strippedStem = canonical.replace(/(?:可靠性|专项|课题|项目|研究|技术)$/u, '');
    if (strippedStem !== canonical && strippedStem.length >= 4) {
      const matchingCanonicals = canonicalCodes.filter((c) => c.startsWith(strippedStem));
      if (matchingCanonicals.length === 1 && !expansionMap.has(strippedStem)) {
        expansionMap.set(strippedStem, canonical);
      }
    }
  }

  const extraSynonyms: Array<[RegExp, string]> = [];
  for (const [stem, target] of expansionMap.entries()) {
    const suffix = target.slice(stem.length);
    if (suffix.length > 0) {
      extraSynonyms.push([
        new RegExp(`${escapeRegExpLiteral(stem)}(?!${escapeRegExpLiteral(suffix)})`, 'g'),
        target,
      ]);
    }
  }

  const dynamicRules: DomainFamilyRule[] = [...canonicalCodes]
    .sort((a, b) => a.localeCompare(b))
    .map((canonical) => {
      const stems = [
        canonical,
        ...Array.from(expansionMap.entries())
          .filter(([, target]) => target === canonical)
          .map(([stem]) => stem),
      ];
      return {
        familyKey: `FAM_YEAR_CODE_${canonical}`,
        canonicalName: canonical,
        shortCode: canonical,
        confidence: 0.98,
        matches: ({ leadTitle, normalizedBody }) =>
          stems.some((s) => leadTitle.includes(s)) || normalizedBody.includes(canonical),
      };
    });

  return {
    expansionMap,
    extraSynonyms,
    familyRules: [...dynamicRules, ...DOMAIN_FAMILY_RULES],
  };
}

function applyDomainSynonyms(
  text: string,
  extraSynonyms?: ReadonlyArray<[RegExp, string]>,
): string {
  let out = text;
  if (extraSynonyms) {
    for (const [pattern, replacement] of extraSynonyms) {
      out = out.replace(pattern, replacement);
    }
  }
  for (const [pattern, replacement] of DOMAIN_SYNONYM_REPLACEMENTS) {
    out = out.replace(pattern, replacement);
  }
  return out;
}

function extractExplicitCodes(
  item: RawWorkItem,
  leadTitle: string,
  yearCodeExpansionMap?: ReadonlyMap<string, string>,
): {
  explicitCodes: string[];
  guillemetTitles: string[];
  englishTokens: string[];
} {
  const fullText = `${leadTitle} ${item.cleanedText} ${item.rawText}`;
  const codes = new Set<string>();
  const guillemets = new Set<string>();
  const english = new Set<string>();

  for (const m of fullText.matchAll(/【([^】]{2,24})】/gu)) {
    const rawBracket = m[1].trim();
    codes.add(yearCodeExpansionMap?.get(rawBracket) ?? rawBracket);
  }
  for (const m of fullText.matchAll(/《([^》]{2,40})》/gu)) {
    const title = m[1].trim();
    guillemets.add(title);
    codes.add(`STD:${title}`);
  }

  // 年份前缀纵向课题简称：要求出现在去动作前缀后的标题起始处，且非量词/英文后缀（排除 SWG26、22个产品）
  const yearPrefixMatch = leadTitle.match(/^(2[0-9])([\u4e00-\u9fa5]{2,10})/u);
  if (yearPrefixMatch) {
    const tail = yearPrefixMatch[2];
    if (!MEASURE_OR_DATE_CHAR_RE.test(tail)) {
      const rawCode = `${yearPrefixMatch[1]}${tail}`;
      let normalizedCode = yearCodeExpansionMap?.get(rawCode) ?? rawCode;
      if (yearCodeExpansionMap && normalizedCode === rawCode) {
        for (const [stem, target] of yearCodeExpansionMap.entries()) {
          if (rawCode.startsWith(stem)) {
            normalizedCode = target;
            break;
          }
        }
      }
      codes.add(normalizedCode);
    }
  }

  // 行动计划课题代号
  for (const m of fullText.matchAll(/行动计划-课题\d+(?:-[\u4e00-\u9fa5A-Za-z0-9]+)?/gu)) {
    codes.add(m[0].trim());
  }

  // 已知英文/缩写代号
  for (const { pattern, canonical } of KNOWN_ENGLISH_CODES) {
    if (pattern.test(fullText)) {
      codes.add(canonical);
      english.add(canonical.toLowerCase());
    }
  }

  const genericFormatWords = new Set([
    'pdf',
    'ppt',
    'ocr',
    'ieee',
    'wos',
    'cnki',
    'json',
    'ssl',
    'https',
    'latex',
    'demo',
    'agent',
    'wind',
    'top100',
    'comtrade',
    'mems',
    'icu',
  ]);
  for (const m of fullText.matchAll(/[A-Za-z][A-Za-z0-9_-]{2,24}/g)) {
    const tok = m[0].toLowerCase();
    if (!genericFormatWords.has(tok)) {
      english.add(tok);
      if (leadTitle.toLowerCase().includes(tok)) {
        codes.add(`ENG:${tok}`);
      }
    }
  }

  return {
    explicitCodes: Array.from(codes),
    guillemetTitles: Array.from(guillemets),
    englishTokens: Array.from(english),
  };
}

function extractCjkBigramsAndTokens(
  text: string,
  extraSynonyms?: ReadonlyArray<[RegExp, string]>,
): string[] {
  const normalized = applyDomainSynonyms(text.toLowerCase(), extraSynonyms);
  const grams: string[] = [];

  for (const m of normalized.matchAll(/[a-z][a-z0-9_-]{1,24}|(?:^|[^a-z0-9])\d{2}[\u4e00-\u9fa5]{2,6}/gu)) {
    const cleanedTok = m[0].replace(/^[^a-z0-9]+/u, '');
    if (/^\d{2}/u.test(cleanedTok) && MEASURE_OR_DATE_CHAR_RE.test(cleanedTok.slice(2))) {
      continue;
    }
    grams.push(`tok:${cleanedTok}`);
  }

  for (const m of normalized.matchAll(/[\u4e00-\u9fa5]{2,}/gu)) {
    const seq = m[0];
    if (STOPWORDS.has(seq)) continue;
    for (let i = 0; i < seq.length - 1; i++) {
      const bg = seq.slice(i, i + 2);
      if (!STOPWORDS.has(bg)) {
        grams.push(bg);
      }
    }
  }

  return grams;
}

function extractFeatures(
  item: RawWorkItem,
  yearCtx?: DynamicYearCodeContext,
): ExtractedItemFeatures {
  const rawLead = extractLeadTitle(item);
  const strippedLead = stripActionAndNoise(rawLead) || rawLead;
  const normalizedLead = applyDomainSynonyms(strippedLead, yearCtx?.extraSynonyms);
  const normalizedBody = applyDomainSynonyms(
    cleanSurfaceText(item.cleanedText || item.rawText),
    yearCtx?.extraSynonyms,
  );
  const { explicitCodes, guillemetTitles, englishTokens } = extractExplicitCodes(
    item,
    strippedLead,
    yearCtx?.expansionMap,
  );
  const titleGrams = extractCjkBigramsAndTokens(normalizedLead, yearCtx?.extraSynonyms);
  const bodyGrams = extractCjkBigramsAndTokens(normalizedBody, yearCtx?.extraSynonyms);

  return {
    item,
    leadTitle: strippedLead,
    normalizedLead,
    normalizedBody,
    explicitCodes,
    guillemetTitles,
    englishTokens,
    titleGrams,
    allTokens: [...titleGrams, ...titleGrams, ...bodyGrams],
  };
}

function diceSimilarity(gramsA: string[], gramsB: string[]): number {
  if (gramsA.length === 0 || gramsB.length === 0) return 0;
  const setA = new Set(gramsA);
  const setB = new Set(gramsB);
  let overlap = 0;
  for (const g of setA) {
    if (setB.has(g)) overlap++;
  }
  return (2 * overlap) / (setA.size + setB.size);
}

function buildIdfMap(featureList: ExtractedItemFeatures[]): Map<string, number> {
  const df = new Map<string, number>();
  const n = Math.max(featureList.length, 1);
  for (const feat of featureList) {
    const unique = new Set(feat.allTokens);
    for (const tok of unique) {
      df.set(tok, (df.get(tok) ?? 0) + 1);
    }
  }
  const idf = new Map<string, number>();
  for (const [tok, count] of df.entries()) {
    idf.set(tok, Math.log(1 + n / (count + 0.5)) + 1);
  }
  return idf;
}

function tfidfCosineSimilarity(
  tokensA: string[],
  tokensB: string[],
  idf: Map<string, number>,
): number {
  if (tokensA.length === 0 || tokensB.length === 0) return 0;
  const vecA = new Map<string, number>();
  const vecB = new Map<string, number>();

  for (const t of tokensA) {
    vecA.set(t, (vecA.get(t) ?? 0) + (idf.get(t) ?? 1));
  }
  for (const t of tokensB) {
    vecB.set(t, (vecB.get(t) ?? 0) + (idf.get(t) ?? 1));
  }

  let dot = 0;
  let normA = 0;
  let normB = 0;
  for (const [t, wA] of vecA.entries()) {
    normA += wA * wA;
    const wB = vecB.get(t);
    if (wB !== undefined) {
      dot += wA * wB;
    }
  }
  for (const wB of vecB.values()) {
    normB += wB * wB;
  }
  if (normA === 0 || normB === 0) return 0;
  return dot / (Math.sqrt(normA) * Math.sqrt(normB));
}

function detectPrototypeStem(title: string): string | null {
  if (!/原型|样机|prototype/iu.test(title)) return null;
  const stem = title
    .replace(ACTION_PREFIX_RE, '')
    .replace(/^(?:高质量|通用|基础|早期|初版|新一代)/u, '')
    .replace(/(?:系统|软件|平台|工具)?(?:原型设计|原型研发|原型开发|原型|样机).*$/u, '')
    .trim();
  return stem.length >= 2 ? stem : null;
}

function parseChineseOrArabicPositiveInt(raw: string): number | null {
  const trimmed = raw.trim();
  if (/^\d+$/.test(trimmed)) {
    const n = Number.parseInt(trimmed, 10);
    return Number.isFinite(n) && n > 0 ? n : null;
  }
  const lower = trimmed.toLowerCase();
  const romanMap: Record<string, number> = { i: 1, ii: 2, iii: 3, iv: 4, v: 5 };
  if (romanMap[lower] !== undefined) {
    return romanMap[lower];
  }
  const digitMap: Record<string, number> = {
    一: 1,
    二: 2,
    三: 3,
    四: 4,
    五: 5,
    六: 6,
    七: 7,
    八: 8,
    九: 9,
  };
  if (trimmed === '十') return 10;
  if (trimmed.length === 1 && digitMap[trimmed] !== undefined) {
    return digitMap[trimmed];
  }
  if (trimmed.startsWith('十') && trimmed.length === 2 && digitMap[trimmed[1]] !== undefined) {
    return 10 + digitMap[trimmed[1]];
  }
  if (trimmed.endsWith('十') && trimmed.length === 2 && digitMap[trimmed[0]] !== undefined) {
    return digitMap[trimmed[0]] * 10;
  }
  if (
    trimmed.length === 3 &&
    trimmed[1] === '十' &&
    digitMap[trimmed[0]] !== undefined &&
    digitMap[trimmed[2]] !== undefined
  ) {
    return digitMap[trimmed[0]] * 10 + digitMap[trimmed[2]];
  }
  return null;
}

function toChineseStageNumeral(n: number): string {
  const table: Record<number, string> = {
    1: '一',
    2: '二',
    3: '三',
    4: '四',
    5: '五',
    6: '六',
    7: '七',
    8: '八',
    9: '九',
    10: '十',
  };
  return table[n] ?? String(n);
}

interface PrimaryTitleZone {
  rawPrimaryTitle: string;
  guillemetTitlesInZone: string[];
  hasExplicitBracket: boolean;
  hasColonTitle: boolean;
  hadLeadingActionVerb: boolean;
}

function extractPrimaryTitleZone(rawTitleOrItem: string | RawWorkItem): PrimaryTitleZone {
  const sourceText =
    typeof rawTitleOrItem === 'string'
      ? String(rawTitleOrItem)
      : String(rawTitleOrItem.cleanedText || rawTitleOrItem.rawText || '');
  const hintText =
    typeof rawTitleOrItem !== 'string' && rawTitleOrItem.extractedTitleHint
      ? String(rawTitleOrItem.extractedTitleHint).trim()
      : '';

  const surface = cleanSurfaceText(sourceText);
  const firstLine = surface.split('\n')[0]?.trim() ?? surface;

  const leadingBracket = firstLine.match(/^(?:【([^】]{1,40})】|\[([^\]]{1,40})\]|［([^］]{1,40})］)/u);
  if (leadingBracket) {
    const inner = (leadingBracket[1] ?? leadingBracket[2] ?? leadingBracket[3] ?? '').trim();
    const guillemets = Array.from(inner.matchAll(/《([^》]{2,45})》/gu), (m) => m[1].trim());
    return {
      rawPrimaryTitle: inner,
      guillemetTitlesInZone: guillemets,
      hasExplicitBracket: true,
      hasColonTitle: false,
      hadLeadingActionVerb: false,
    };
  }

  const colonMatch = firstLine.match(/^([^：:\n，,。；;]{2,32}?)\s*[：:](.*)$/u);
  if (colonMatch) {
    const rawPrefix = colonMatch[1].trim();
    const afterColon = colonMatch[2].trim();
    const isEnumerationIntro = /^(?:分别是|包括|如下|具体如下|主要有)/u.test(afterColon);

    if (rawPrefix.replace(/^[《【\[［]|[》】\]］]$/gu, '').trim() === '标准草案') {
      const stdInAfter = firstLine.match(/《([^》]{2,45})》/u);
      if (stdInAfter) {
        const stdTitle = stdInAfter[1].trim();
        return {
          rawPrimaryTitle: stdTitle,
          guillemetTitlesInZone: [stdTitle],
          hasExplicitBracket: true,
          hasColonTitle: true,
          hadLeadingActionVerb: false,
        };
      }
    }

    const prefixBracket = rawPrefix.match(/^(?:【([^】]{1,40})】|\[([^\]]{1,40})\]|［([^］]{1,40})］)$/u);
    const unwrappedPrefix = prefixBracket
      ? (prefixBracket[1] ?? prefixBracket[2] ?? prefixBracket[3] ?? '').trim()
      : rawPrefix;
    const strippedPrefix = stripActionAndNoise(unwrappedPrefix) || unwrappedPrefix;
    const hadLeadingActionVerb = strippedPrefix !== unwrappedPrefix.replace(/^[【\[《]|[】\]》]$/gu, '').trim();
    const guillemets = Array.from(rawPrefix.matchAll(/《([^》]{2,45})》/gu), (m) => m[1].trim());

    return {
      rawPrimaryTitle: strippedPrefix,
      guillemetTitlesInZone: guillemets,
      hasExplicitBracket: Boolean(prefixBracket) || guillemets.length > 0,
      hasColonTitle: !isEnumerationIntro,
      hadLeadingActionVerb,
    };
  }

  const guillemetsInFirstLine = Array.from(firstLine.matchAll(/《([^》]{2,45})》/gu), (m) =>
    m[1].trim(),
  );
  if (guillemetsInFirstLine.length > 0) {
    return {
      rawPrimaryTitle: guillemetsInFirstLine[0],
      guillemetTitlesInZone: guillemetsInFirstLine,
      hasExplicitBracket: true,
      hasColonTitle: false,
      hadLeadingActionVerb: false,
    };
  }

  if (hintText.length >= 2) {
    const strippedHint = stripActionAndNoise(hintText) || hintText;
    return {
      rawPrimaryTitle: strippedHint,
      guillemetTitlesInZone: [],
      hasExplicitBracket: /^[【\[《［]/u.test(hintText),
      hasColonTitle: true,
      hadLeadingActionVerb: strippedHint !== hintText.replace(/^[【\[《]|[】\]》]$/gu, '').trim(),
    };
  }

  const firstClause = truncateCleanly(firstLine.split(/[，,；;。]/u)[0]?.trim() ?? firstLine, 42);
  const strippedClause = stripActionAndNoise(firstClause) || firstClause;
  return {
    rawPrimaryTitle: strippedClause,
    guillemetTitlesInZone: [],
    hasExplicitBracket: false,
    hasColonTitle: false,
    hadLeadingActionVerb:
      strippedClause !== firstClause.replace(/^[【\[《]|[】\]》]$/gu, '').trim(),
  };
}

function normalizeTitleCopy(rawTitle: string): string {
  return rawTitle
    .normalize('NFKC')
    .replace(/[-—–－‒―_]+/gu, '-')
    .replace(/\s*-\s*/gu, '-')
    .replace(/[【［\[]/gu, '[')
    .replace(/[】］\]]/gu, ']')
    .replace(/[（(]/gu, '(')
    .replace(/[）)]/gu, ')')
    .replace(/^\[([^\]]+)\]$|^《([^》]+)》$/u, (_, a, b) => (a ?? b ?? '').trim())
    .replace(/\s+/gu, ' ')
    .trim()
    .toLowerCase();
}

export function extractIdentitySlots(
  rawTitleOrItem: string | RawWorkItem,
  context?: {
    sheetProjectNames?: ReadonlySet<string>;
    priorAliases?: ReadonlySet<string>;
  },
): IdentitySlots {
  const zone = extractPrimaryTitleZone(rawTitleOrItem);
  const nfkcPrimary = zone.rawPrimaryTitle
    .normalize('NFKC')
    .replace(/[-—–－‒―_]+/gu, '-')
    .replace(/\s*-\s*/gu, '-')
    .replace(/^[【\[《［]|[】\]》］]$/gu, '')
    .replace(/\s+/gu, ' ')
    .trim();
  const normalizedTitle = normalizeTitleCopy(zone.rawPrimaryTitle);

  // 1. projectYears: 2-digit project year at title start or backed by sheet/prior context
  const projectYears: string[] = [];
  let strippedYearPrefixLen = 0;
  const yearMatch = nfkcPrimary.match(/^(2[0-9])(?!\d)(?:-|\s+)?([\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z0-9]*)/u);
  if (yearMatch) {
    const yearDigits = yearMatch[1];
    const tail = yearMatch[2];
    const isCjkProjectStem = /^[\u4e00-\u9fa5]{2,}/u.test(tail);
    const isQuantityOrDate = QUANTITY_OR_DATE_TAIL_RE.test(tail);
    if (isCjkProjectStem && !isQuantityOrDate) {
      const candidateCode = `${yearDigits}${tail.slice(0, 2)}`;
      const backedByContext =
        Boolean(
          context?.sheetProjectNames &&
            Array.from(context.sheetProjectNames).some((n) =>
              n.normalize('NFKC').replace(/[-—–－_ ]+/gu, '').includes(candidateCode),
            ),
        ) ||
        Boolean(
          context?.priorAliases &&
            Array.from(context.priorAliases).some((n) =>
              n.normalize('NFKC').replace(/[-—–－_ ]+/gu, '').includes(candidateCode),
            ),
        );
      if (!zone.hadLeadingActionVerb || backedByContext || /(?:课题|项目|专项|可靠性)/u.test(tail)) {
        projectYears.push(yearDigits);
        const prefixMatch = nfkcPrimary.match(/^2[0-9](?:-|\s+)*/u);
        strippedYearPrefixLen = prefixMatch ? prefixMatch[0].length : 2;
      }
    }
  }

  // 2. topicNumbers: 课题7 vs 课题8, 任务1 vs 任务2, 子课题1 vs 子课题2
  const topicSet = new Set<string>();
  for (const m of nfkcPrimary.matchAll(
    /(子课题|课题|任务|专题|标段)\s*([0-9]{1,2}|[一二三四五六七八九十]{1,3})(?![0-9])/gu,
  )) {
    const parsed = parseChineseOrArabicPositiveInt(m[2]);
    if (parsed !== null) {
      topicSet.add(`${m[1]}${parsed}`);
    }
  }
  for (const m of nfkcPrimary.matchAll(
    /第\s*([0-9]{1,2}|[一二三四五六七八九十]{1,3})\s*(子课题|课题|任务|专题|标段)/gu,
  )) {
    const parsed = parseChineseOrArabicPositiveInt(m[1]);
    if (parsed !== null) {
      topicSet.add(`${m[2]}${parsed}`);
    }
  }
  const topicNumbers = Array.from(topicSet);

  // 3. standardCodes: explicit national/industry/international numbers & STD:<guillemet>
  const stdSet = new Set<string>();
  let maskedForEnglish = nfkcPrimary;
  const stdNumRe =
    /\b(GB\/T|GB|YY\/T|YY|SJ\/T|SJ|JB\/T|JB|JJF|JJG|T\/[A-Za-z0-9]+|ISO\/IEC|ISO|IEC|ASTM)\s*(\d{2,6}(?:[.-]\d{1,4})?(?:\s*-\s*(?:19|20)\d{2})?)\b/giu;
  for (const m of nfkcPrimary.matchAll(stdNumRe)) {
    const prefix = m[1].toUpperCase();
    const num = m[2].replace(/\s+/g, '');
    stdSet.add(`${prefix}${num}`);
    maskedForEnglish = maskedForEnglish.replace(m[0], ' ');
  }
  for (const g of zone.guillemetTitlesInZone) {
    const normG = g.normalize('NFKC').replace(/\s+/g, '').trim();
    if (normG.length >= 2) {
      stdSet.add(`STD:${normG}`);
    }
  }
  const standardCodes = Array.from(stdSet);

  // 4. modelSpecs: voltage/power/frequency/spec parameters in primary title
  const specSet = new Set<string>();
  const unitSpecRe =
    /(?<![A-Za-z0-9])(\d+(?:\.\d+)?)\s*(kv|mv|kw|mw|ghz|mhz|khz|hz|nm|um|μm|mm|cm|db|gbps|mbps|ma|v|w|g|t)(?![A-Za-z0-9])/giu;
  for (const m of maskedForEnglish.matchAll(unitSpecRe)) {
    const num = m[1];
    const unit = m[2].toLowerCase().replace('μm', 'um');
    specSet.add(`${num}${unit}`);
    maskedForEnglish = maskedForEnglish.replace(m[0], ' ');
  }
  for (const m of nfkcPrimary.matchAll(/(?<![0-9])(\d{2,4})\s*排/gu)) {
    specSet.add(`${m[1]}排`);
  }
  const modelSpecs = Array.from(specSet);

  // 5. phaseStages: 一期 vs 二期, 一阶段 vs 二阶段
  const phaseSet = new Set<string>();
  for (const m of nfkcPrimary.matchAll(
    /(?:第\s*)?([1-9]|[一二三四五六七八九十]|i{1,3}|iv|v)\s*(期|阶段)(?![刊末初间限望待])/giu,
  )) {
    const parsed = parseChineseOrArabicPositiveInt(m[1]);
    if (parsed !== null && parsed <= 10) {
      phaseSet.add(`${toChineseStageNumeral(parsed)}${m[2]}`);
    }
  }
  const phaseStages = Array.from(phaseSet);

  // 6. distinctiveEnglishCodes: known project codes & >=3-char non-generic English codes in title
  const engSet = new Set<string>();
  for (const { pattern, canonical } of KNOWN_ENGLISH_CODES) {
    const globalPattern = new RegExp(
      pattern.source,
      pattern.flags.includes('g') ? pattern.flags : `${pattern.flags}g`,
    );
    if (globalPattern.test(maskedForEnglish)) {
      engSet.add(canonical);
      maskedForEnglish = maskedForEnglish.replace(globalPattern, ' ');
    }
  }
  for (const m of maskedForEnglish.matchAll(/[A-Za-z][A-Za-z0-9]{2,24}/g)) {
    const rawTok = m[0];
    const lowerTok = rawTok.toLowerCase();
    if (!GENERIC_ENGLISH_STOPWORDS.has(lowerTok)) {
      engSet.add(rawTok);
    }
  }
  const distinctiveEnglishCodes = Array.from(engSet);

  // 7. prototypeKind & prototypeStem
  let prototypeKind: 'prototype' | 'subsystem' | undefined;
  let prototypeStem: string | undefined;
  const detectedProto = detectPrototypeStem(nfkcPrimary);
  if (detectedProto) {
    prototypeKind = 'prototype';
    prototypeStem = detectedProto;
  } else if (
    /(?:传感器专项管理系统|传感器专家库|专家库系统|医疗装备专项管理系统|重点专项指南库|传感器专项指南管理软件|传感器指南合并工具|传感器指南信息展示系统)/u.test(
      nfkcPrimary,
    )
  ) {
    prototypeKind = 'subsystem';
    prototypeStem = '专项管理';
  } else {
    const subMatch = nfkcPrimary.match(
      /^([\u4e00-\u9fa5A-Za-z0-9]{2,10}?)(专项管理|光学检测|数据采集|智能检测|质量管理|设备管理|资产管理|声学成像|缺陷检测)(?:系统|平台|软件|子系统|工具)$/u,
    );
    if (subMatch && !/^(?:高质量|通用|基础|早期|初版|新一代)$/u.test(subMatch[1])) {
      prototypeKind = 'subsystem';
      prototypeStem = subMatch[2];
    }
  }

  // 8. strippedStem & scopeSuffix (§4.3.4: strip only recognized year & 项目/课题/专项; record 系统/平台/研究/标准)
  let workingStem =
    strippedYearPrefixLen > 0 ? nfkcPrimary.slice(strippedYearPrefixLen).trim() : nfkcPrimary;
  workingStem = workingStem.replace(/^[-/\s]+/u, '').trim();

  while (/(?:项目|课题|专项)$/u.test(workingStem)) {
    const next = workingStem.replace(/(?:项目|课题|专项)$/u, '').trim();
    if (next.length < 2) break;
    workingStem = next;
  }

  let scopeSuffix: IdentityScopeSuffix | undefined;
  const scopeMatch = workingStem.match(/(系统|平台|研究|标准)$/u);
  if (scopeMatch) {
    scopeSuffix = scopeMatch[1] as IdentityScopeSuffix;
  }
  const strippedStem = workingStem.replace(/\s+/g, '').toLowerCase();

  // 9. isProperName (§4.3.1, §4.3.3, §4.3.5)
  const startsWithQuantifier = /^\d+\s*[个项类条份篇张幅本家名位次轮天周月年日号种套台度章版]/u.test(
    nfkcPrimary,
  );
  const hasHardProperSlot =
    projectYears.length > 0 ||
    standardCodes.length > 0 ||
    distinctiveEnglishCodes.length > 0 ||
    topicNumbers.length > 0 ||
    prototypeKind !== undefined;

  let matchedDomainFamily = false;
  const syntheticItem: RawWorkItem =
    typeof rawTitleOrItem === 'string'
      ? {
          spanId: 'tmp',
          month: 1,
          sheetName: 'Sheet1',
          cellRef: 'B3',
          section: 'actual',
          categoryId: 6,
          itemIndex: 0,
          rawText: rawTitleOrItem,
          cleanedText: rawTitleOrItem,
          extractedTitleHint: zone.rawPrimaryTitle,
          itemizedDays: null,
          categoryCellDays: 0,
          isTruncatedFragment: false,
        }
      : rawTitleOrItem;
  const probeFeat: ExtractedItemFeatures = {
    item: syntheticItem,
    leadTitle: nfkcPrimary,
    normalizedLead: nfkcPrimary,
    normalizedBody: cleanSurfaceText(syntheticItem.cleanedText || syntheticItem.rawText),
    explicitCodes: [...distinctiveEnglishCodes, ...standardCodes],
    guillemetTitles: zone.guillemetTitlesInZone,
    englishTokens: distinctiveEnglishCodes.map((c) => c.toLowerCase()),
    titleGrams: [],
    allTokens: [],
  };
  if (DOMAIN_FAMILY_RULES.some((rule) => rule.matches(probeFeat))) {
    matchedDomainFamily = true;
  }

  const matchedExternalContext =
    (nfkcPrimary.length >= 2 &&
      Boolean(
        context?.sheetProjectNames &&
          Array.from(context.sheetProjectNames).some((n) => {
            const norm = n.normalize('NFKC').trim();
            return norm.length >= 2 && (norm === nfkcPrimary || nfkcPrimary.includes(norm));
          }),
      )) ||
    (nfkcPrimary.length >= 2 &&
      Boolean(
        context?.priorAliases &&
          Array.from(context.priorAliases).some((n) => {
            const norm = n.normalize('NFKC').trim();
            return norm.length >= 2 && (norm === nfkcPrimary || nfkcPrimary.includes(norm));
          }),
      ));

  const isRoutineScattered = ROUTINE_SCATTERED_ACTIVITY_RE.test(nfkcPrimary);
  const domainCoreAfterOfficeStrip = nfkcPrimary
    .replace(GENERIC_OFFICE_STRIP_RE, '')
    .replace(/[^A-Za-z0-9\u4e00-\u9fa5]+/gu, '');

  let isProperName = false;
  if (!startsWithQuantifier && nfkcPrimary.length >= 2) {
    if (hasHardProperSlot || matchedDomainFamily || matchedExternalContext) {
      isProperName = true;
    } else if (!isRoutineScattered && domainCoreAfterOfficeStrip.length >= 2) {
      if (zone.hasExplicitBracket) {
        isProperName = true;
      } else if (
        /(?:系统|平台|软件|原型|样机|装置|专项|课题|项目|工程|研究|标准|规程|规范|白皮书|数据库|知识库|专家库|指南库|子库|图谱|插件|脚本|程序|合同|预研|验收|整改|助手|网关|工具|模块|算法|模型|仿真|研制|研发|攻关|开发|建设|升级|改造|可靠性|安全性|稳定性|一致性|兼容性)$/u.test(
          nfkcPrimary,
        )
      ) {
        isProperName = true;
      } else if (zone.hasColonTitle && domainCoreAfterOfficeStrip.length >= 3) {
        isProperName = true;
      }
    }
  }

  return {
    normalizedTitle,
    strippedStem,
    ...(scopeSuffix ? { scopeSuffix } : {}),
    projectYears,
    topicNumbers,
    standardCodes,
    modelSpecs,
    phaseStages,
    ...(prototypeKind ? { prototypeKind } : {}),
    ...(prototypeStem ? { prototypeStem } : {}),
    distinctiveEnglishCodes,
    isProperName,
  };
}

function extractSubsystemFacet(slots: IdentitySlots): string {
  const t = slots.strippedStem;
  if (t.includes('指南')) return '指南';
  if (t.includes('专家库')) return '专家库';
  const pStem = (slots.prototypeStem ?? '').toLowerCase();
  const withoutStem = pStem ? t.replace(pStem, '') : t;
  return withoutStem
    .replace(/^(?:高质量|通用|基础|早期|初版|新一代)/u, '')
    .replace(/(?:系统|平台|软件|子系统|工具|管理|库)+$/u, '')
    .replace(/[-/()[\]\s]+/gu, '')
    .trim();
}

export function checkPairwiseIdentityConflict(
  a: IdentitySlots,
  b: IdentitySlots,
): { conflict: boolean; reasons: string[] } {
  const reasons: string[] = [];

  // 1. Conflicting project years (e.g. 23 vs 24)
  if (a.projectYears.length > 0 && b.projectYears.length > 0) {
    const overlap = a.projectYears.some((y) => b.projectYears.includes(y));
    if (!overlap) {
      reasons.push(`立项年份冲突（${a.projectYears.join('/')} vs ${b.projectYears.join('/')}）`);
    }
  }

  // 2. Conflicting topic / task numbers (e.g. 课题7 vs 课题8, 任务1 vs 任务2)
  if (a.topicNumbers.length > 0 && b.topicNumbers.length > 0) {
    const groupByPrefix = (items: ReadonlyArray<string>): Map<string, string[]> => {
      const map = new Map<string, string[]>();
      for (const tok of items) {
        const m = tok.match(/^([^\d]+)(\d+)$/u);
        const prefix = m ? m[1] : 'topic';
        const list = map.get(prefix) ?? [];
        list.push(tok);
        map.set(prefix, list);
      }
      return map;
    };
    const mapA = groupByPrefix(a.topicNumbers);
    const mapB = groupByPrefix(b.topicNumbers);
    for (const [prefix, listA] of mapA.entries()) {
      const listB = mapB.get(prefix);
      if (listB && listB.length > 0 && !listA.some((v) => listB.includes(v))) {
        reasons.push(`课题/任务编号冲突（${listA.join('/')} vs ${listB.join('/')}）`);
      }
    }
  }

  // 3. Conflicting standard numbers or guillemet standard titles
  const stdNumsA = a.standardCodes.filter((c) => !c.startsWith('STD:'));
  const stdNumsB = b.standardCodes.filter((c) => !c.startsWith('STD:'));
  if (stdNumsA.length > 0 && stdNumsB.length > 0) {
    if (!stdNumsA.some((c) => stdNumsB.includes(c))) {
      reasons.push(`标准编号冲突（${stdNumsA.join('/')} vs ${stdNumsB.join('/')}）`);
    }
  }
  const stdTitlesA = a.standardCodes
    .filter((c) => c.startsWith('STD:'))
    .map((c) => c.slice(4));
  const stdTitlesB = b.standardCodes
    .filter((c) => c.startsWith('STD:'))
    .map((c) => c.slice(4));
  if (stdTitlesA.length > 0 && stdTitlesB.length > 0) {
    const overlap = stdTitlesA.some((tA) =>
      stdTitlesB.some((tB) => tA === tB || (tA.length >= 4 && tB.includes(tA)) || (tB.length >= 4 && tA.includes(tB))),
    );
    if (!overlap) {
      reasons.push(`标准名称冲突（${stdTitlesA.join('/')} vs ${stdTitlesB.join('/')}）`);
    }
  }

  // 4. Conflicting model / voltage / spec parameters (e.g. 120kv vs 125kv)
  if (a.modelSpecs.length > 0 && b.modelSpecs.length > 0) {
    if (!a.modelSpecs.some((m) => b.modelSpecs.includes(m))) {
      reasons.push(`型号/规格参数冲突（${a.modelSpecs.join('/')} vs ${b.modelSpecs.join('/')}）`);
    }
  }

  // 5. Conflicting project phase / stage (e.g. 一期 vs 二期, 一阶段 vs 二阶段)
  if (a.phaseStages.length > 0 && b.phaseStages.length > 0) {
    if (!a.phaseStages.some((p) => b.phaseStages.includes(p))) {
      reasons.push(`项目期次/阶段冲突（${a.phaseStages.join('/')} vs ${b.phaseStages.join('/')}）`);
    }
  }

  // 6. Prototype parent vs specialized child subsystem & sibling subsystems
  if (
    (a.prototypeKind === 'prototype' && b.prototypeKind === 'subsystem') ||
    (b.prototypeKind === 'prototype' && a.prototypeKind === 'subsystem')
  ) {
    reasons.push(`原型与专门化子系统边界冲突（${a.normalizedTitle} vs ${b.normalizedTitle}）`);
  } else if ((a.prototypeKind === 'prototype') !== (b.prototypeKind === 'prototype')) {
    const proto = a.prototypeKind === 'prototype' ? a : b;
    const other = a.prototypeKind === 'prototype' ? b : a;
    const stem = (proto.prototypeStem ?? '').toLowerCase();
    if (stem.length >= 2 && other.strippedStem.includes(stem)) {
      const residual = other.strippedStem
        .replace(stem, '')
        .replace(/^(?:高质量|通用|基础|早期|初版|新一代)/u, '')
        .replace(/(?:系统|平台|软件|工具|子系统|管理|流程|及项目)+$/u, '')
        .replace(/[-/()[\]\s]+/gu, '')
        .trim();
      if (residual.length >= 2) {
        reasons.push(`原型与专门化子系统边界冲突（${proto.normalizedTitle} vs ${other.normalizedTitle}）`);
      }
    }
  } else if (
    a.prototypeKind === 'subsystem' &&
    b.prototypeKind === 'subsystem' &&
    a.prototypeStem &&
    a.prototypeStem === b.prototypeStem
  ) {
    const facetA = extractSubsystemFacet(a);
    const facetB = extractSubsystemFacet(b);
    if (
      facetA.length >= 2 &&
      facetB.length >= 2 &&
      facetA !== facetB &&
      !facetA.includes(facetB) &&
      !facetB.includes(facetA)
    ) {
      reasons.push(`专门化子系统边界冲突（${facetA} vs ${facetB}）`);
    }
  }

  return {
    conflict: reasons.length > 0,
    reasons,
  };
}

export function checkGroupIdentityConflict(
  list: ReadonlyArray<IdentitySlots>,
): { conflict: boolean; reasons: string[] } {
  const reasonSet = new Set<string>();
  for (let i = 0; i < list.length; i++) {
    for (let j = i + 1; j < list.length; j++) {
      const res = checkPairwiseIdentityConflict(list[i], list[j]);
      if (res.conflict) {
        for (const r of res.reasons) {
          reasonSet.add(r);
        }
      }
    }
  }
  return {
    conflict: reasonSet.size > 0,
    reasons: Array.from(reasonSet),
  };
}

function hasHardCodeConflict(a: ExtractedItemFeatures, b: ExtractedItemFeatures): boolean {
  if (checkPairwiseIdentityConflict(extractIdentitySlots(a.item), extractIdentitySlots(b.item)).conflict) {
    return true;
  }
  if (a.guillemetTitles.length > 0 && b.guillemetTitles.length === 0) {
    const mentionsGuillemetTitle = a.guillemetTitles.some((g) => b.item.cleanedText.includes(g));
    if (!mentionsGuillemetTitle) return true;
  }
  if (b.guillemetTitles.length > 0 && a.guillemetTitles.length === 0) {
    const mentionsGuillemetTitle = b.guillemetTitles.some((g) => a.item.cleanedText.includes(g));
    if (!mentionsGuillemetTitle) return true;
  }
  return false;
}

// ============================================================================
// 3. 聚类工作簇结构、主类别权重选择与计划桥接（Signal C）
// ============================================================================

interface WorkingCluster {
  id: string;
  familyRule?: DomainFamilyRule;
  canonicalName: string;
  shortCode?: string;
  actualFeatures: ExtractedItemFeatures[];
  planBridgeSpans: RawWorkItem[];
  unambiguousPlanSpans: Set<string>;
  confidence: number;
  rationales: string[];
  parentProjectId?: string;
  childProjectIds: string[];
}

function sortSpansDeterministically(spans: RawWorkItem[]): RawWorkItem[] {
  return [...spans].sort((a, b) => {
    if (a.month !== b.month) return a.month - b.month;
    if (a.categoryId !== b.categoryId) return a.categoryId - b.categoryId;
    if (a.itemIndex !== b.itemIndex) return a.itemIndex - b.itemIndex;
    return a.spanId.localeCompare(b.spanId);
  });
}

function estimateSpanWeightDays(
  item: RawWorkItem,
  monthCategoryCounts: Map<string, number>,
): number {
  if (item.itemizedDays !== null && item.itemizedDays > 0) {
    return item.itemizedDays;
  }
  const key = `${item.month}:${item.categoryId}`;
  const count = Math.max(monthCategoryCounts.get(key) ?? 1, 1);
  if (item.categoryCellDays > 0) {
    return item.categoryCellDays / count;
  }
  return 1;
}

function computeCategoriesForCluster(
  actualSpans: RawWorkItem[],
  planBridgeSpans: RawWorkItem[],
  unambiguousPlanSpanIds: Set<string>,
  monthCategoryCounts: Map<string, number>,
): {
  primaryCategoryId: ITEICategoryId;
  observedCategories: ITEICategoryId[];
} {
  const catSet = new Set<ITEICategoryId>();
  const weights = new Map<ITEICategoryId, number>();
  const latestActualMonth = new Map<ITEICategoryId, number>();

  for (const s of actualSpans) {
    catSet.add(s.categoryId);
    const estDays = estimateSpanWeightDays(s, monthCategoryCounts);
    const catPenalty = s.categoryId === 8 ? -1.5 : 0;
    const w = estDays + 2.0 + s.month * 0.35 + catPenalty;
    weights.set(s.categoryId, (weights.get(s.categoryId) ?? 0) + w);
    latestActualMonth.set(
      s.categoryId,
      Math.max(latestActualMonth.get(s.categoryId) ?? 0, s.month),
    );
  }

  for (const p of planBridgeSpans) {
    if (unambiguousPlanSpanIds.has(p.spanId)) {
      catSet.add(p.categoryId);
      weights.set(p.categoryId, (weights.get(p.categoryId) ?? 0) + 0.25);
    }
  }

  const observedCategories = Array.from(catSet).sort((a, b) => a - b) as ITEICategoryId[];
  let bestCat: ITEICategoryId = actualSpans[0]?.categoryId ?? 6;
  let bestWeight = -Infinity;

  for (const cat of observedCategories) {
    const w = weights.get(cat) ?? 0;
    if (w > bestWeight) {
      bestWeight = w;
      bestCat = cat;
    } else if (w === bestWeight) {
      const mCat = latestActualMonth.get(cat) ?? 0;
      const mBest = latestActualMonth.get(bestCat) ?? 0;
      if (mCat > mBest) {
        bestCat = cat;
      }
    }
  }

  return {
    primaryCategoryId: bestCat,
    observedCategories,
  };
}

function matchDomainFamily(
  feat: ExtractedItemFeatures,
  rules: readonly DomainFamilyRule[] = DOMAIN_FAMILY_RULES,
): DomainFamilyRule | undefined {
  for (const rule of rules) {
    if (rule.matches(feat)) {
      return rule;
    }
  }
  return undefined;
}

function clusterMaxAffinityToPlan(
  cluster: WorkingCluster,
  planFeat: ExtractedItemFeatures,
  idf: Map<string, number>,
  familyRules: readonly DomainFamilyRule[] = DOMAIN_FAMILY_RULES,
): number {
  if (
    cluster.familyRule &&
    matchDomainFamily(planFeat, familyRules)?.familyKey === cluster.familyRule.familyKey
  ) {
    return 0.95;
  }

  let best = 0;
  for (const af of cluster.actualFeatures) {
    if (hasHardCodeConflict(af, planFeat)) continue;

    const sharedCode = af.explicitCodes.some(
      (c) => !/^(?:ENG:)?(?:swg26|nqi)$/i.test(c) && planFeat.explicitCodes.includes(c),
    );
    if (sharedCode) {
      best = Math.max(best, 0.92);
      continue;
    }

    if (
      af.normalizedLead.length >= 3 &&
      (planFeat.normalizedBody.includes(af.normalizedLead) ||
        planFeat.normalizedLead.includes(af.normalizedLead))
    ) {
      best = Math.max(best, 0.86);
      continue;
    }

    const titleDice = diceSimilarity(af.titleGrams, planFeat.titleGrams);
    const bodyCos = tfidfCosineSimilarity(af.allTokens, planFeat.allTokens, idf);
    best = Math.max(best, 0.5 * titleDice + 0.5 * bodyCos);
  }
  return best;
}

// ============================================================================
// 4. 仲裁项生成（FRAGMENT_DISCARD / HOURS_CONFLICT / PHANTOM_HOURS_CONFIRM / CATEGORY_DRIFT / ENTITY_MERGE）
// ============================================================================

function collectDeduplicatedAnomalies(bundle: IngestionBundle): IngestionAnomaly[] {
  const seenIds = new Set<string>();
  const seenSemanticKeys = new Set<string>();
  const result: IngestionAnomaly[] = [];

  const allCandidates = [
    ...(bundle.allAnomalies ?? []),
    ...bundle.reports.flatMap((r) => r.anomalies ?? []),
  ];

  for (const anom of allCandidates) {
    const semKey = `${anom.type}:${anom.month ?? 0}:${anom.categoryId ?? 0}:${anom.spanId ?? ''}`;
    if (seenIds.has(anom.id) || seenSemanticKeys.has(semKey)) {
      continue;
    }
    seenIds.add(anom.id);
    seenSemanticKeys.add(semKey);
    result.push(anom);
  }

  return result;
}

function formatSpanQuote(item: RawWorkItem): string {
  const snippet = (item.rawText || item.cleanedText).replace(/\s+/g, ' ').trim();
  return `[${item.month}月 ${item.cellRef}] ${snippet}`;
}

function buildAnomalyArbitrations(
  bundle: IngestionBundle,
  anomalies: IngestionAnomaly[],
  discardedItems: RawWorkItem[],
): { arbitrations: ArbitrationItem[]; discardedSpanIds: string[] } {
  const arbitrations: ArbitrationItem[] = [];
  const discardedSet = new Set<string>();

  const reportByMonth = new Map(bundle.reports.map((r) => [r.month, r]));

  for (const item of discardedItems) {
    if (discardedSet.has(item.spanId)) continue;
    discardedSet.add(item.spanId);
    const catName = ITEI_CATEGORY_MAP[item.categoryId].name;
    arbitrations.push({
      id: `arb-fragment-${item.spanId}`,
      kind: 'FRAGMENT_DISCARD',
      title: `${item.month}月「${catName}」残缺片段丢弃确认`,
      summary: `检测到疑似未写完的半截废片“${item.cleanedText || item.rawText}”（单元格账面天数 ${item.categoryCellDays} 天），默认推荐丢弃。`,
      confidence: 0.96,
      month: item.month,
      categoryId: item.categoryId,
      evidenceSpans: [item.spanId],
      evidenceQuotes: [formatSpanQuote(item)],
      options: [
        {
          optionId: 'discard',
          label: '丢弃残缺废片（推荐）',
          description: '从正式述职正文与项目聚类中剔除，仅保留于工时审计与溯源日志',
          payload: {
            action: 'discard',
            discard: true,
            spanId: item.spanId,
          },
        },
        {
          optionId: 'keep',
          label: '保留该条目',
          description: '将该条目视作有效工作记录保留在对应类别中',
          payload: {
            action: 'keep',
            discard: false,
            spanId: item.spanId,
          },
        },
      ],
      recommendedOptionId: 'discard',
      selectedOptionId: 'discard',
    });
  }

  for (const anom of anomalies) {
    if (anom.type === 'TRUNCATED_FRAGMENT') {
      const sid = anom.spanId ?? `M${String(anom.month ?? 0).padStart(2, '0')}#frag`;
      if (discardedSet.has(sid)) continue;
      discardedSet.add(sid);
      arbitrations.push({
        id: `arb-fragment-${sid}`,
        kind: 'FRAGMENT_DISCARD',
        title: `${anom.month ?? ''}月残缺片段丢弃确认`,
        summary: anom.message,
        confidence: 0.95,
        month: anom.month,
        categoryId: anom.categoryId,
        evidenceSpans: anom.spanId ? [anom.spanId] : [],
        evidenceQuotes: [anom.message],
        options: [
          {
            optionId: 'discard',
            label: '丢弃残缺废片（推荐）',
            description: '从正式述职正文与项目聚类中剔除',
            payload: { action: 'discard', discard: true, spanId: sid },
          },
          {
            optionId: 'keep',
            label: '保留该条目',
            description: '保留为有效条目',
            payload: { action: 'keep', discard: false, spanId: sid },
          },
        ],
        recommendedOptionId: 'discard',
        selectedOptionId: 'discard',
      });
    }
  }

  for (const anom of anomalies) {
    if (anom.type !== 'HOURS_MISMATCH') continue;
    const month = anom.month ?? 1;
    const categoryId = (anom.categoryId ?? 6) as ITEICategoryId;
    const rep = reportByMonth.get(month);
    const catItems =
      rep?.actualItems.filter(
        (i) => i.categoryId === categoryId && !discardedSet.has(i.spanId),
      ) ?? [];

    const markedCatItems = catItems.filter(
      (i) => resolveCentiDaysFromNumberOrCenti(i.itemizedCentiDays, i.itemizedDays) !== null,
    );
    if (rep && markedCatItems.length === 0) {
      continue;
    }

    const itemizedCenti =
      rep !== undefined
        ? markedCatItems.reduce(
            (acc, i) =>
              acc + (resolveCentiDaysFromNumberOrCenti(i.itemizedCentiDays, i.itemizedDays) ?? 0),
            0,
          )
        : (resolveCentiDaysFromNumberOrCenti(anom.itemizedSumCentiDays, anom.itemizedSumDays) ?? 0);
    const cellCenti =
      resolveCentiDaysFromNumberOrCenti(
        rep?.categoryActualCentiDays?.[categoryId],
        rep?.categoryActualDays[categoryId],
      ) ??
      resolveCentiDaysFromNumberOrCenti(anom.cellCentiDays, anom.cellDays) ??
      resolveCentiDaysFromNumberOrCenti(
        catItems[0]?.categoryCellCentiDays,
        catItems[0]?.categoryCellDays,
      ) ??
      0;

    if (itemizedCenti === cellCenti) {
      continue;
    }

    const itemizedDays = centiDaysToDays(itemizedCenti);
    const cellDays = centiDaysToDays(cellCenti);
    const itemizedFmt = formatCentiDays(itemizedCenti);
    const cellFmt = formatCentiDays(cellCenti);
    const maxFmt = formatCentiDays(Math.max(itemizedCenti, cellCenti));

    const recommendedOptionId = itemizedCenti >= cellCenti ? 'itemized' : 'cell';
    const catName = ITEI_CATEGORY_MAP[categoryId].name;
    const cellRef = anom.cellRef ?? `B${2 + categoryId}`;

    arbitrations.push({
      id: `arb-hours-m${String(month).padStart(2, '0')}-cat${categoryId}`,
      kind: 'HOURS_CONFLICT',
      title: `${month}月「${catName}」账实工时不一致（分项 ${itemizedFmt} 天 vs C列 ${cellFmt} 天）`,
      summary: `${month}月 ${cellRef} 各子项工时合计 ${itemizedFmt} 天，与 C 列填报小计 ${cellFmt} 天不符，推荐取较大有效口径（${maxFmt} 天）避免漏记。`,
      confidence: 0.92,
      month,
      categoryId,
      evidenceSpans: catItems.map((i) => i.spanId),
      evidenceQuotes:
        catItems.length > 0
          ? catItems.map(formatSpanQuote)
          : [`[${month}月 ${cellRef}] ${anom.message}`],
      options: [
        {
          optionId: 'itemized',
          label: `按 B 列分项工时之和核定（${itemizedFmt} 天）`,
          description: `采用单元格内各子条目“- X”分项标记加总值 ${itemizedFmt} 天`,
          payload: {
            mode: 'itemized',
            centiDays: itemizedCenti,
            days: itemizedDays,
            resolvedDays: itemizedDays,
            month,
            categoryId,
          },
        },
        {
          optionId: 'cell',
          label: `按 C 列分类账面小计核定（${cellFmt} 天）`,
          description: `采用月报 C 列工作量单元格填报值 ${cellFmt} 天`,
          payload: {
            mode: 'cell',
            centiDays: cellCenti,
            days: cellDays,
            resolvedDays: cellDays,
            month,
            categoryId,
          },
        },
      ],
      recommendedOptionId,
      selectedOptionId: recommendedOptionId,
    });
  }

  for (const anom of anomalies) {
    if (anom.type !== 'PHANTOM_HOURS') continue;
    const month = anom.month ?? 1;
    const categoryId = (anom.categoryId ?? 8) as ITEICategoryId;
    const rep = reportByMonth.get(month);
    const cellCenti =
      resolveCentiDaysFromNumberOrCenti(anom.cellCentiDays, anom.cellDays) ??
      resolveCentiDaysFromNumberOrCenti(
        rep?.categoryActualCentiDays?.[categoryId],
        rep?.categoryActualDays[categoryId],
      ) ??
      0;
    const cellDays = centiDaysToDays(cellCenti);
    const cellFmt = formatCentiDays(cellCenti);
    const catName = ITEI_CATEGORY_MAP[categoryId].name;
    const cellRef = anom.cellRef ?? `B${2 + categoryId}`;

    arbitrations.push({
      id: `arb-phantom-m${String(month).padStart(2, '0')}-cat${categoryId}`,
      kind: 'PHANTOM_HOURS_CONFIRM',
      title: `${month}月「${catName}」无文本账面工时确认（${cellFmt} 天）`,
      summary: `${month}月 ${cellRef} 未填写具体工作条目文本，但 C 列记录了 ${cellFmt} 天工时。默认保留计入该类别调整工时以与原月报账面总和对齐，且不伪造正文项目。`,
      confidence: 0.9,
      month,
      categoryId,
      evidenceSpans: anom.spanId ? [anom.spanId] : [],
      evidenceQuotes: [`[${month}月 ${cellRef}] B列空白无条目文本，C列填报 ${cellFmt} 天`],
      options: [
        {
          optionId: 'keep_in_category',
          label: `保留计入「${catName}」类别总工时（${cellFmt} 天，推荐）`,
          description: '作为类别内非项目工时计入总账，确保与原 Excel 合计一致且不在正文编造条目',
          payload: {
            action: 'keep_in_category',
            keep: true,
            centiDays: cellCenti,
            days: cellDays,
            resolvedDays: cellDays,
            month,
            categoryId,
          },
        },
        {
          optionId: 'zero_out',
          label: '置零剔除该笔无文本工时（0 天）',
          description: '不计入该类别与全年核定总工时',
          payload: {
            action: 'zero_out',
            keep: false,
            days: 0,
            resolvedDays: 0,
            month,
            categoryId,
          },
        },
      ],
      recommendedOptionId: 'keep_in_category',
      selectedOptionId: 'keep_in_category',
    });
  }

  return {
    arbitrations,
    discardedSpanIds: Array.from(discardedSet),
  };
}

function buildClusterArbitrations(clusters: DisambiguatedCluster[]): ArbitrationItem[] {
  const arbitrations: ArbitrationItem[] = [];

  for (const cluster of clusters) {
    const allClusterSpans = [...cluster.actualSpans, ...cluster.planBridgeSpans];

    if (cluster.observedCategories.length > 1) {
      const options: ArbitrationOption[] = cluster.observedCategories.map((catId) => {
        const catDef = ITEI_CATEGORY_MAP[catId];
        const actualMonthsInCat = Array.from(
          new Set(
            cluster.actualSpans
              .filter((s) => s.categoryId === catId)
              .map((s) => `${s.month}月`),
          ),
        );
        const planMonthsInCat = Array.from(
          new Set(
            cluster.planBridgeSpans
              .filter((s) => s.categoryId === catId)
              .map((s) => `${s.month}月计划`),
          ),
        );
        const monthNote = [...actualMonthsInCat, ...planMonthsInCat].join('、') || '跨月关联';
        const isRec = catId === cluster.primaryCategoryId;

        return {
          optionId: `cat_${catId}`,
          label: `${catDef.fullLabel}${isRec ? '（推荐主归属）' : ''}`,
          description: `出现于：${monthNote}；将该项目的跨月工时与成果统一归口至${catDef.fullLabel}`,
          payload: {
            categoryId: catId,
            primaryCategoryId: catId,
            projectId: cluster.projectId,
          },
        };
      });

      const recommendedOptionId = `cat_${cluster.primaryCategoryId}`;
      const catNames = cluster.observedCategories
        .map((id) => ITEI_CATEGORY_MAP[id].name)
        .join(' / ');

      arbitrations.push({
        id: `arb-drift-${cluster.projectId}`,
        kind: 'CATEGORY_DRIFT',
        title: `项目跨业务类别游移归口：${cluster.canonicalName}`,
        summary: `“${cluster.canonicalName}”在不同月份横跨「${catNames}」填报，推荐归口至权重与最新进度最高的${ITEI_CATEGORY_MAP[cluster.primaryCategoryId].fullLabel}。`,
        confidence: cluster.confidence,
        categoryId: cluster.primaryCategoryId,
        projectId: cluster.projectId,
        evidenceSpans: allClusterSpans.map((s) => s.spanId),
        evidenceQuotes: allClusterSpans.slice(0, 6).map(formatSpanQuote),
        options,
        recommendedOptionId,
        selectedOptionId: recommendedOptionId,
      });
    }

    if (cluster.aliases.length > 1 && cluster.confidence < 0.9) {
      arbitrations.push({
        id: `arb-merge-${cluster.projectId}`,
        kind: 'ENTITY_MERGE',
        title: `跨月项目更名/简称归并确认：${cluster.canonicalName}`,
        summary: `检测到跨月多种表述（${cluster.aliases.join(' / ')}）指向同一项目实体（置信度 ${(cluster.confidence * 100).toFixed(0)}%），请确认是否合并。`,
        confidence: cluster.confidence,
        categoryId: cluster.primaryCategoryId,
        projectId: cluster.projectId,
        evidenceSpans: allClusterSpans.map((s) => s.spanId),
        evidenceQuotes: allClusterSpans.slice(0, 6).map(formatSpanQuote),
        options: [
          {
            optionId: 'merge',
            label: `合并为「${cluster.canonicalName}」（推荐）`,
            description: cluster.mergeRationale,
            payload: {
              action: 'merge',
              merge: true,
              projectId: cluster.projectId,
            },
          },
          {
            optionId: 'keep_separate',
            label: '保持拆分独立计列',
            description: '按各月原始标题拆分为独立项目条目，不进行跨月合并',
            payload: {
              action: 'keep_separate',
              merge: false,
              projectId: cluster.projectId,
            },
          },
        ],
        recommendedOptionId: 'merge',
        selectedOptionId: 'merge',
      });
    }
  }

  return arbitrations;
}

function fnv1aHash6(input: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < input.length; i++) {
    hash ^= input.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return (hash >>> 0).toString(16).padStart(8, '0').slice(0, 6);
}

export interface DisambiguationPatchInput extends LlmDisambiguationPatch {
  merges?: Array<
    NonNullable<LlmDisambiguationPatch['merges']>[number] & {
      anchorSpanIds?: string[];
      sourceAnchorSpanIds?: Record<string, string[]> | string[][];
      canonicalName?: string;
    }
  >;
  renames?: Array<
    NonNullable<LlmDisambiguationPatch['renames']>[number] & {
      anchorSpanIds?: string[];
      previousCanonicalName?: string;
    }
  >;
  fissions?: Array<
    NonNullable<LlmDisambiguationPatch['fissions']>[number] & {
      anchorSpanIds?: string[];
      parentAnchorSpanIds?: string[];
      childAnchorSpanIds?: Record<string, string[]> | string[][];
      parentCanonicalName?: string;
    }
  >;
}

export function resolveClusterProjectId(
  clusters: ReadonlyArray<{
    projectId: string;
    canonicalName: string;
    shortCode?: string;
    aliases: string[];
    actualSpans: ReadonlyArray<{ spanId: string }>;
  }>,
  lookup: {
    projectId?: string;
    anchorSpanIds?: string[];
    canonicalName?: string;
  },
): string | null {
  if (lookup.projectId) {
    const exact = clusters.find((c) => c.projectId === lookup.projectId);
    if (exact) return exact.projectId;
  }

  if (lookup.anchorSpanIds && lookup.anchorSpanIds.length > 0) {
    const anchorSet = new Set(lookup.anchorSpanIds.filter(Boolean));
    if (anchorSet.size > 0) {
      let bestId: string | null = null;
      let bestOverlap = 0;
      for (const c of clusters) {
        let overlap = 0;
        for (const s of c.actualSpans) {
          if (anchorSet.has(s.spanId)) {
            overlap += 1;
          }
        }
        if (overlap > bestOverlap) {
          bestOverlap = overlap;
          bestId = c.projectId;
        }
      }
      if (bestOverlap > 0 && bestId !== null) {
        return bestId;
      }
    }
  }

  if (lookup.canonicalName) {
    const byCanonical = clusters.find((c) => c.canonicalName === lookup.canonicalName);
    if (byCanonical) return byCanonical.projectId;
    const byAlias = clusters.find((c) => c.aliases.includes(lookup.canonicalName!));
    if (byAlias) return byAlias.projectId;
  }

  return null;
}

// ============================================================================
// 5. 主流程：专名异写候选探测、散活保量、推荐候选采纳与原型裂变 DAG 构建
// ============================================================================

const COMPLETE_BUSINESS_VERB_RE =
  /(完成|开展|推进|编写|撰写|整理|参与|参加|协助|修改|开发|完善|梳理|跟进|准备|合并|讨论|调研|设计|测试|部署|修订|核实|补充|汇总|维护|优化|更新|实现|验收|交付|申报|评审|归档|巡检|培训|答辩|汇报|启动|组织|形成|协调|分析|处理|处置|申请|构建|搭建|支撑|搜集|收集|查阅|检索|盘点|检查|核查|排查|自查|清查|采购|报销|接待|值班|保障|运维|管理|统计|填报|录入|校对|审核|审批|备案|登记|联络|对接|沟通|升级|定级|分级|评级|立项|结题|鉴定|标定|校准|调试|联调)/u;

const COMPLETE_BUSINESS_HEAD_NOUN_RE =
  /(资料|材料|文献|台账|报告|方案|草案|大纲|手册|指南|规范|标准|纪要|总结|计划|清单|目录|档案|合同|协议|专利|软著|论文|专著|白皮书|蓝皮书|会议|例会|年会|研讨会|论证会|评审会|工作|事务|事项|任务|业务|经费|预算|决算|资产|设备|仪器|平台|系统)$/u;

const COMPLETE_JI_WORD_SUFFIX_RE =
  /(?:升级|定级|分级|评级|晋级|越级|降级|调级|能级|量级|密级|职级|品级|等级|层级|[一二三四五六七八九十百千万零两0-9]+级|[微纳毫厘分千]米级)$/u;

function countRegexMatches(str: string, re: RegExp): number {
  const m = str.match(re);
  return m ? m.length : 0;
}

function hasExplicitFragmentTruncation(compact: string): boolean {
  if (compact.length === 1) return true;
  if (countRegexMatches(compact, /[（(]/g) > countRegexMatches(compact, /[）)]/g)) return true;
  if (countRegexMatches(compact, /【/g) > countRegexMatches(compact, /】/g)) return true;
  if (countRegexMatches(compact, /\[/g) > countRegexMatches(compact, /\]/g)) return true;
  if (countRegexMatches(compact, /《/g) > countRegexMatches(compact, /》/g)) return true;
  if (countRegexMatches(compact, /“/g) > countRegexMatches(compact, /”/g)) return true;
  if (/(?:[：:、，,/—–\-~…]|\.{2,})$/u.test(compact)) return true;
  if (
    compact.length <= 10 &&
    /(?:的|地|得|及|与|和|或|对|于|向|按|由|为|在|从|关于|针对|面向|围绕|以及|及其|基于|依托)$/u.test(
      compact,
    )
  ) {
    return true;
  }
  if (compact.length <= 6 && /级$/u.test(compact) && !COMPLETE_JI_WORD_SUFFIX_RE.test(compact)) {
    return true;
  }
  return false;
}

function isCompleteStandaloneBusinessPhrase(compact: string): boolean {
  if (compact.length > 6) return true;
  if (/[。；;!?？]/u.test(compact)) return true;
  if (COMPLETE_BUSINESS_VERB_RE.test(compact)) return true;
  if (compact.length >= 4 && COMPLETE_BUSINESS_HEAD_NOUN_RE.test(compact)) return true;
  return false;
}

function shouldDiscardAsFragment(
  item: RawWorkItem,
  truncatedAnomalySpanIds: ReadonlySet<string>,
): boolean {
  const itemizedCenti = resolveCentiDaysFromNumberOrCenti(
    item.itemizedCentiDays,
    item.itemizedDays,
  );
  const cellCenti =
    resolveCentiDaysFromNumberOrCenti(item.categoryCellCentiDays, item.categoryCellDays) ?? 0;
  const compact = cleanSurfaceText(item.cleanedText || item.rawText).replace(/\s+/g, '');
  if (compact.length === 0) {
    return Boolean(item.isTruncatedFragment || truncatedAnomalySpanIds.has(item.spanId));
  }
  if (itemizedCenti !== null && itemizedCenti > 0) {
    return false;
  }
  const explicitTrunc = hasExplicitFragmentTruncation(compact);
  if (!explicitTrunc && isCompleteStandaloneBusinessPhrase(compact)) {
    return false;
  }
  if (item.isTruncatedFragment || truncatedAnomalySpanIds.has(item.spanId)) {
    return true;
  }
  if (explicitTrunc) {
    return cellCenti === 0 || itemizedCenti === null;
  }
  return false;
}

/**
 * 提取不经 NFKC、大小写、连字符或空白折叠的原始表面专名标题：
 * 仅明确相同（零全半角/连接符/空格/别名差异）且无硬冲突的专名才在 baseClusters 中归集。
 */
function extractSurfaceProperTitle(item: RawWorkItem): string {
  let raw = '';
  if (item.extractedTitleHint && item.extractedTitleHint.trim().length >= 2) {
    raw = item.extractedTitleHint.trim();
  } else {
    const firstLine =
      cleanSurfaceText(item.cleanedText || item.rawText)
        .split('\n')[0]
        ?.trim() ?? '';
    const leadingBracket = firstLine.match(/^(?:【([^】]{1,40})】|\[([^\]]{1,40})\])/u);
    if (leadingBracket) {
      raw = (leadingBracket[1] ?? leadingBracket[2] ?? '').trim();
    } else {
      const colonMatch = firstLine.match(/^([^：:\n，,。；;]{2,32}?)\s*[：:](.*)$/u);
      if (colonMatch) {
        const prefix = colonMatch[1].trim();
        const afterColon = colonMatch[2].trim();
        const isEnum = /^(?:分别是|包括|如下|具体如下|主要有)/u.test(afterColon);
        if (prefix.replace(/^[《【\[]|[》】\]]$/gu, '').trim() === '标准草案') {
          const stdMatch = firstLine.match(/《([^》]{2,45})》/u);
          raw = stdMatch ? stdMatch[1].trim() : prefix;
        } else if (!isEnum) {
          raw = prefix;
        }
      }
      if (!raw) {
        const guillemet = firstLine.match(/《([^》]{2,45})》/u);
        if (guillemet) {
          raw = guillemet[1].trim();
        } else {
          const firstClause = firstLine.split(/[，,；;。]/u)[0]?.trim() ?? firstLine;
          raw = truncateCleanly(firstClause, 36);
        }
      }
    }
  }

  const stripped = raw
    .replace(LIST_PREFIX_RE, '')
    .replace(ACTION_PREFIX_RE, '')
    .replace(/[（(](?:配合|协助)[^)）]*[)）]/gu, '')
    .replace(/^[【\[《]|[】\]》]$/gu, '')
    .trim();
  return stripped || raw || '未命名工作项';
}

function levenshteinDistance(a: string, b: string): number {
  if (a === b) return 0;
  const m = a.length;
  const n = b.length;
  if (m === 0) return n;
  if (n === 0) return m;
  let prev = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    const curr = [i];
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      curr[j] = Math.min(prev[j] + 1, curr[j - 1] + 1, prev[j - 1] + cost);
    }
    prev = curr;
  }
  return prev[n];
}

const CORE_ANTONYM_PAIRS: ReadonlyArray<[string, string]> = [
  ['可靠', '安全'],
  ['硬件', '软件'],
  ['前端', '后端'],
  ['前道', '后道'],
  ['线上', '线下'],
  ['国内', '国际'],
  ['纵向', '横向'],
];

function detectCoreAntonymDifference(textA: string, textB: string): string | null {
  for (const [left, right] of CORE_ANTONYM_PAIRS) {
    const aHasL = textA.includes(left);
    const aHasR = textA.includes(right);
    const bHasL = textB.includes(left);
    const bHasR = textB.includes(right);
    if ((aHasL && !aHasR && bHasR && !bHasL) || (aHasR && !aHasL && bHasL && !bHasR)) {
      return `${left} vs ${right}`;
    }
  }
  const normA = textA.replace(/进出口/g, '');
  const normB = textB.replace(/进出口/g, '');
  if (
    (normA.includes('进口') && !normA.includes('出口') && normB.includes('出口') && !normB.includes('进口')) ||
    (normA.includes('出口') && !normA.includes('进口') && normB.includes('进口') && !normB.includes('出口'))
  ) {
    return '进口 vs 出口';
  }
  return null;
}

function makeCanonicalSpanPairKey(spanA: SourceSpanId, spanB: SourceSpanId): string {
  return spanA <= spanB ? `${spanA}::${spanB}` : `${spanB}::${spanA}`;
}

function hasFullwidthAscii(str: string): boolean {
  return /[０-９Ａ-Ｚａ-ｚ［］－]/u.test(str);
}

function inferClusterDomainFamily(
  cluster: Pick<DisambiguatedCluster, 'canonicalName' | 'actualSpans'>,
  familyRules: readonly DomainFamilyRule[] = DOMAIN_FAMILY_RULES,
): DomainFamilyRule | undefined {
  for (const span of cluster.actualSpans) {
    const feat = extractFeatures(span);
    const matched = matchDomainFamily(feat, familyRules);
    if (matched) {
      return matched;
    }
  }
  return undefined;
}

function computeContentStableProjectId(
  params: {
    canonicalName: string;
    shortCode?: string;
    familyKey?: string;
    isProperName: boolean;
    actualSpans: ReadonlyArray<RawWorkItem>;
  },
  usedIds: Set<string>,
): string {
  const sortedSpans = sortSpansDeterministically([...params.actualSpans]);
  const firstActual = sortedSpans[0];
  const slugBase = (params.shortCode ?? params.canonicalName)
    .replace(/[^\u4e00-\u9fa5A-Za-z0-9]+/gu, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 20);

  let identityKey: string;
  if (!params.isProperName) {
    identityKey = `scattered:${firstActual?.spanId ?? ''}:${params.canonicalName
      .trim()
      .toLowerCase()}:${firstActual?.categoryId ?? 8}`;
  } else {
    const nonBroadShort =
      params.shortCode && !/^(?:swg26|nqi)$/i.test(params.shortCode) ? params.shortCode : '';
    const useShortAsPrimary =
      nonBroadShort &&
      (params.canonicalName === nonBroadShort ||
        params.canonicalName.includes(nonBroadShort));
    identityKey = (
      params.familyKey ||
      (useShortAsPrimary ? nonBroadShort : '') ||
      (params.canonicalName && params.canonicalName !== '未命名工作项'
        ? params.canonicalName
        : `${firstActual?.cleanedText ?? ''}:${firstActual?.categoryId ?? 8}`)
    )
      .trim()
      .replace(/\s+/g, ' ')
      .toLowerCase();
  }

  const hash6 = fnv1aHash6(identityKey);
  const baseId = `proj_${slugBase || 'item'}_${hash6}`;
  let candidateId = baseId;
  let suffix = 2;
  while (usedIds.has(candidateId)) {
    candidateId = `${baseId}_${suffix++}`;
  }
  usedIds.add(candidateId);
  return candidateId;
}

function applyPrototypeFissionDagOnClusters(
  clusters: DisambiguatedCluster[],
  familyRules: readonly DomainFamilyRule[] = DOMAIN_FAMILY_RULES,
): void {
  const stripFissionRationales = (rationale: string): string =>
    rationale
      .split('；')
      .filter(
        (part) =>
          part.length > 0 &&
          !part.startsWith('由早期原型「') &&
          !part.startsWith('中期裂变演化为 '),
      )
      .join('；');

  for (const c of clusters) {
    c.parentProjectId = undefined;
    c.childProjectIds = [];
    c.mergeRationale = stripFissionRationales(c.mergeRationale);
  }

  const familyByClusterId = new Map<string, DomainFamilyRule | undefined>();
  for (const c of clusters) {
    familyByClusterId.set(c.projectId, inferClusterDomainFamily(c, familyRules));
  }

  for (const parent of clusters) {
    if (parent.actualSpans.length === 0) continue;
    const parentMonths = parent.actualSpans.map((s) => s.month);
    const parentMinMonth = Math.min(...parentMonths);
    const parentMaxMonth = Math.max(...parentMonths);

    const parentFamily = familyByClusterId.get(parent.projectId);
    const isDomainPrototype = Boolean(parentFamily?.isPrototypeParent);
    const genericProtoStem =
      detectPrototypeStem(parent.canonicalName) ??
      parent.actualSpans.map((s) => detectPrototypeStem(extractLeadTitle(s))).find(Boolean) ??
      null;

    if (!isDomainPrototype && !genericProtoStem) {
      continue;
    }

    const matchedChildren: DisambiguatedCluster[] = [];
    for (const child of clusters) {
      if (child.projectId === parent.projectId || child.parentProjectId) continue;
      if (child.actualSpans.length === 0) continue;
      const childFamily = familyByClusterId.get(child.projectId);
      if (childFamily?.isPrototypeParent) continue;
      if (detectPrototypeStem(child.canonicalName)) continue;

      const childMinMonth = Math.min(...child.actualSpans.map((s) => s.month));
      if (!(parentMinMonth < childMinMonth && parentMaxMonth <= childMinMonth)) {
        continue;
      }

      const domainGroupMatch =
        isDomainPrototype &&
        parentFamily?.fissionDomainGroup !== undefined &&
        parentFamily.fissionDomainGroup === childFamily?.fissionDomainGroup;

      const stemLineageMatch =
        genericProtoStem !== null &&
        (child.canonicalName.includes(genericProtoStem) ||
          child.actualSpans.some((s) => extractLeadTitle(s).includes(genericProtoStem)));

      if (domainGroupMatch || stemLineageMatch) {
        matchedChildren.push(child);
      }
    }

    if (matchedChildren.length >= 2) {
      for (const child of matchedChildren) {
        child.parentProjectId = parent.projectId;
        if (!parent.childProjectIds.includes(child.projectId)) {
          parent.childProjectIds.push(child.projectId);
        }
        const childNote = `由早期原型「${parent.canonicalName}」（${parentMinMonth}–${parentMaxMonth}月）中期裂变演进`;
        child.mergeRationale = child.mergeRationale
          ? `${child.mergeRationale}；${childNote}`
          : childNote;
      }
      const parentNote = `中期裂变演化为 ${matchedChildren.length} 个专门化子系统：${matchedChildren
        .map((c) => c.canonicalName)
        .join('、')}`;
      parent.mergeRationale = parent.mergeRationale
        ? `${parent.mergeRationale}；${parentNote}`
        : parentNote;
    }
  }
}

function chooseShortCodeForBaseCluster(
  surfaceTitle: string,
  slots: IdentitySlots,
  priorBaseline?: PriorDocxBaseline | null,
): string | undefined {
  if (slots.projectYears.length > 0 && !hasFullwidthAscii(surfaceTitle)) {
    const cleanYearCode = surfaceTitle.match(/^2[0-9][\u4e00-\u9fa5]{2,12}/u);
    if (cleanYearCode) {
      return cleanYearCode[0];
    }
  }
  if (priorBaseline?.knownProjectAliases) {
    for (const known of priorBaseline.knownProjectAliases) {
      const code = known.canonicalCode.trim();
      if (code.length >= 2 && (surfaceTitle === code || surfaceTitle.includes(code))) {
        return code;
      }
    }
  }
  if (slots.distinctiveEnglishCodes.length > 0) {
    return slots.distinctiveEnglishCodes[0];
  }
  for (const rule of DOMAIN_FAMILY_RULES) {
    if (rule.shortCode && surfaceTitle === rule.canonicalName) {
      return rule.shortCode;
    }
  }
  return undefined;
}

function pickBestCanonicalNameFromClusters(
  clusters: ReadonlyArray<DisambiguatedCluster>,
  slotsBySpanId: Readonly<Record<SourceSpanId, IdentitySlots>>,
  options?: {
    preferYeared?: boolean;
    preferEnglishCanonical?: string;
    preferLatest?: boolean;
  },
): { canonicalName: string; shortCode?: string } {
  const candidates = clusters.map((c) => {
    const repSlots =
      (c.actualSpans[0] ? slotsBySpanId[c.actualSpans[0].spanId] : undefined) ??
      extractIdentitySlots(c.canonicalName);
    const maxMonth = Math.max(...c.actualSpans.map((s) => s.month), 0);
    return { cluster: c, slots: repSlots, maxMonth };
  });

  if (options?.preferLatest) {
    const sortedLatest = [...candidates].sort(
      (a, b) => b.maxMonth - a.maxMonth || b.cluster.canonicalName.length - a.cluster.canonicalName.length,
    );
    const top = sortedLatest[0];
    const shortCode =
      top?.cluster.shortCode ??
      candidates.map((x) => x.cluster.shortCode).find((s) => s !== undefined);
    return {
      canonicalName: top?.cluster.canonicalName ?? '未命名工作项',
      shortCode,
    };
  }

  const scored = [...candidates].sort((a, b) => {
    const scoreOf = (entry: (typeof candidates)[number]): number => {
      let score = 0;
      const name = entry.cluster.canonicalName;
      if (!hasFullwidthAscii(name)) score += 40;
      if (entry.slots.projectYears.length > 0) {
        score += options?.preferYeared ? 60 : 30;
        if (!/^2[0-9]\s*[-—–－_]/u.test(name)) score += 15;
      }
      if (
        options?.preferEnglishCanonical &&
        name.includes(options.preferEnglishCanonical)
      ) {
        score += 35;
      }
      if (entry.slots.distinctiveEnglishCodes.length > 0 && !/\s/.test(name)) {
        score += 15;
      }
      score += Math.min(name.length, 24) * 0.5;
      score += entry.maxMonth * 0.2;
      return score;
    };
    return scoreOf(b) - scoreOf(a);
  });

  const best = scored[0];
  let chosenName = best?.cluster.canonicalName ?? '未命名工作项';
  if (hasFullwidthAscii(chosenName)) {
    chosenName = chosenName
      .normalize('NFKC')
      .replace(/^(2[0-9])\s*[-—–－_]\s*(?=[\u4e00-\u9fa5])/u, '$1')
      .trim();
  }
  const shortCode =
    options?.preferEnglishCanonical ??
    best?.cluster.shortCode ??
    candidates.map((x) => x.cluster.shortCode).find((s) => s !== undefined);
  return {
    canonicalName: chosenName,
    shortCode,
  };
}

export function detectNearDuplicateProperNames(
  bundle: IngestionBundle,
  priorBaseline?: PriorDocxBaseline | null,
): {
  baseClusters: DisambiguatedCluster[];
  candidates: ProperNameMergeCandidate[];
  identitySlotsBySpanId: Record<SourceSpanId, IdentitySlots>;
  discardedSpanIds: SourceSpanId[];
  arbitrations: ArbitrationItem[];
} {
  const anomalies = collectDeduplicatedAnomalies(bundle);
  const truncatedAnomalySpanIds = new Set(
    anomalies
      .filter((a) => a.type === 'TRUNCATED_FRAGMENT' && a.spanId)
      .map((a) => a.spanId!),
  );

  const sheetProjectNames = new Set<string>();
  for (const rep of bundle.reports) {
    for (const row of rep.projectRows ?? []) {
      if (row.name && row.name.trim().length >= 2) {
        sheetProjectNames.add(row.name.trim());
      }
    }
  }
  const priorAliases = new Set<string>();
  for (const known of priorBaseline?.knownProjectAliases ?? []) {
    if (known.canonicalCode && known.canonicalCode.trim().length >= 2) {
      priorAliases.add(known.canonicalCode.trim());
    }
  }
  const slotContext = { sheetProjectNames, priorAliases };

  const validActualItems: RawWorkItem[] = [];
  const validPlanItems: RawWorkItem[] = [];
  const discardedItems: RawWorkItem[] = [];
  const monthCategoryCounts = new Map<string, number>();
  const identitySlotsBySpanId: Record<SourceSpanId, IdentitySlots> = {};

  const sortedReports = [...bundle.reports].sort((a, b) => a.month - b.month);
  for (const report of sortedReports) {
    for (const item of report.actualItems) {
      identitySlotsBySpanId[item.spanId] = extractIdentitySlots(item, slotContext);
      if (shouldDiscardAsFragment(item, truncatedAnomalySpanIds)) {
        discardedItems.push(item);
      } else {
        validActualItems.push(item);
        const key = `${item.month}:${item.categoryId}`;
        monthCategoryCounts.set(key, (monthCategoryCounts.get(key) ?? 0) + 1);
      }
    }
    for (const pItem of report.planItems) {
      identitySlotsBySpanId[pItem.spanId] = extractIdentitySlots(pItem, slotContext);
      if (pItem.isTruncatedFragment || truncatedAnomalySpanIds.has(pItem.spanId)) {
        discardedItems.push(pItem);
      } else {
        validPlanItems.push(pItem);
      }
    }
  }

  const yearCtx = buildDynamicYearCodeContext(bundle, priorBaseline, validActualItems);
  const actualFeatures = validActualItems.map((item) => extractFeatures(item, yearCtx));
  const planFeatures = validPlanItems.map((item) => extractFeatures(item, yearCtx));
  const idf = buildIdfMap([...actualFeatures, ...planFeatures]);

  // Phase 1: 构建 baseClusters（散活逐条独立；仅原始表面标题严格相同且零冲突的明确专名归集）
  interface BaseWorkingGroup {
    id: string;
    surfaceTitle: string;
    isProperName: boolean;
    shortCode?: string;
    familyRule?: DomainFamilyRule;
    actualFeatures: ExtractedItemFeatures[];
    planBridgeSpans: RawWorkItem[];
    unambiguousPlanSpans: Set<string>;
    rationales: string[];
  }

  const baseGroups: BaseWorkingGroup[] = [];
  const exactProperBySurfaceTitle = new Map<string, BaseWorkingGroup[]>();

  for (const feat of actualFeatures) {
    const slots = identitySlotsBySpanId[feat.item.spanId];
    const surfaceTitle = extractSurfaceProperTitle(feat.item);
    const matchedFamily = slots.isProperName
      ? matchDomainFamily(feat, DOMAIN_FAMILY_RULES)
      : undefined;

    if (slots.isProperName) {
      const existingList = exactProperBySurfaceTitle.get(surfaceTitle) ?? [];
      let targetGroup: BaseWorkingGroup | undefined;
      for (const candidateGroup of existingList) {
        const groupSlots = [
          ...candidateGroup.actualFeatures.map((af) => identitySlotsBySpanId[af.item.spanId]),
          slots,
        ];
        if (!checkGroupIdentityConflict(groupSlots).conflict) {
          targetGroup = candidateGroup;
          break;
        }
      }

      if (targetGroup) {
        targetGroup.actualFeatures.push(feat);
        if (!targetGroup.familyRule && matchedFamily) {
          targetGroup.familyRule = matchedFamily;
        }
        if (!targetGroup.rationales.includes('跨月明确相同专名归集')) {
          targetGroup.rationales.push('跨月明确相同专名归集');
        }
        continue;
      }

      const newGroup: BaseWorkingGroup = {
        id: '',
        surfaceTitle,
        isProperName: true,
        shortCode: chooseShortCodeForBaseCluster(surfaceTitle, slots, priorBaseline),
        familyRule: matchedFamily,
        actualFeatures: [feat],
        planBridgeSpans: [],
        unambiguousPlanSpans: new Set(),
        rationales: ['独立专名项目条目'],
      };
      existingList.push(newGroup);
      exactProperBySurfaceTitle.set(surfaceTitle, existingList);
      baseGroups.push(newGroup);
    } else {
      baseGroups.push({
        id: '',
        surfaceTitle,
        isProperName: false,
        actualFeatures: [feat],
        planBridgeSpans: [],
        unambiguousPlanSpans: new Set(),
        rationales: ['独立日常工作事项'],
      });
    }
  }

  // 将无歧义下月计划挂载到最佳匹配的专名 baseGroup（仅供对照与跨类线索，不计入工时）
  const toProbeWorkingCluster = (g: BaseWorkingGroup): WorkingCluster => ({
    id: g.id,
    familyRule: g.familyRule,
    canonicalName: g.surfaceTitle,
    shortCode: g.shortCode,
    actualFeatures: g.actualFeatures,
    planBridgeSpans: g.planBridgeSpans,
    unambiguousPlanSpans: g.unambiguousPlanSpans,
    confidence: 0.96,
    rationales: g.rationales,
    childProjectIds: [],
  });

  for (const pFeat of planFeatures) {
    const pSlots = identitySlotsBySpanId[pFeat.item.spanId];
    const compound = isCompoundMultiProjectPlan(pFeat.item.cleanedText);
    let topGroup: BaseWorkingGroup | undefined;
    let topAffinity = 0;
    let secondAffinity = 0;

    for (const bg of baseGroups) {
      if (!bg.isProperName) continue;
      const groupSlots = bg.actualFeatures.map((af) => identitySlotsBySpanId[af.item.spanId]);
      if (checkGroupIdentityConflict([...groupSlots, pSlots]).conflict) continue;

      const affinity = clusterMaxAffinityToPlan(
        toProbeWorkingCluster(bg),
        pFeat,
        idf,
        DOMAIN_FAMILY_RULES,
      );
      if (affinity > topAffinity) {
        secondAffinity = topAffinity;
        topAffinity = affinity;
        topGroup = bg;
      } else if (affinity > secondAffinity) {
        secondAffinity = affinity;
      }
    }

    if (topGroup && topAffinity >= 0.38) {
      if (!topGroup.planBridgeSpans.some((s) => s.spanId === pFeat.item.spanId)) {
        topGroup.planBridgeSpans.push(pFeat.item);
      }
      if (!compound && topAffinity - secondAffinity >= 0.15) {
        topGroup.unambiguousPlanSpans.add(pFeat.item.spanId);
      }
    }
  }

  // 确定性排序与内容稳定 projectId 分配
  baseGroups.sort((a, b) => {
    const minA = Math.min(...a.actualFeatures.map((f) => f.item.month));
    const minB = Math.min(...b.actualFeatures.map((f) => f.item.month));
    if (minA !== minB) return minA - minB;
    const catA = a.actualFeatures[0]?.item.categoryId ?? 8;
    const catB = b.actualFeatures[0]?.item.categoryId ?? 8;
    if (catA !== catB) return catA - catB;
    return (a.actualFeatures[0]?.item.spanId ?? '').localeCompare(
      b.actualFeatures[0]?.item.spanId ?? '',
    );
  });

  const usedBaseIds = new Set<string>();
  const baseClusters: DisambiguatedCluster[] = baseGroups.map((bg) => {
    const actualSpans = sortSpansDeterministically(bg.actualFeatures.map((f) => f.item));
    const planBridgeSpans = sortSpansDeterministically(bg.planBridgeSpans);
    const exactFamilyKey =
      bg.familyRule && bg.surfaceTitle === bg.familyRule.canonicalName
        ? bg.familyRule.familyKey
        : undefined;
    const projectId = computeContentStableProjectId(
      {
        canonicalName: bg.surfaceTitle,
        shortCode: bg.shortCode,
        familyKey: exactFamilyKey,
        isProperName: bg.isProperName,
        actualSpans,
      },
      usedBaseIds,
    );
    bg.id = projectId;

    if (
      bg.isProperName &&
      priorBaseline?.knownProjectAliases?.some(
        (k) =>
          bg.surfaceTitle.includes(k.canonicalCode) ||
          (bg.shortCode !== undefined && k.canonicalCode.includes(bg.shortCode)),
      )
    ) {
      bg.rationales.push(`对齐 ${priorBaseline.year ?? '上年'} 年度考核表延续项目基线`);
    }

    const { primaryCategoryId, observedCategories } = computeCategoriesForCluster(
      actualSpans,
      planBridgeSpans,
      bg.unambiguousPlanSpans,
      monthCategoryCounts,
    );
    const aliases = Array.from(
      new Set([
        bg.surfaceTitle,
        ...planBridgeSpans
          .map((p) => stripActionAndNoise(extractLeadTitle(p)))
          .filter((t) => t.length >= 2),
      ]),
    );

    return {
      projectId,
      canonicalName: bg.surfaceTitle,
      ...(bg.shortCode ? { shortCode: bg.shortCode } : {}),
      aliases,
      primaryCategoryId,
      observedCategories,
      childProjectIds: [],
      confidence: 0.96,
      actualSpans,
      planBridgeSpans,
      mergeRationale: Array.from(new Set(bg.rationales)).join('；'),
    };
  });

  applyPrototypeFissionDagOnClusters(baseClusters, DOMAIN_FAMILY_RULES);

  // Phase 2: 生成专名异写合并候选 ProperNameMergeCandidate[]（疑似异写在采纳前保持独立）
  const baseClusterOrder = new Map(baseClusters.map((c, idx) => [c.projectId, idx]));
  const baseClusterById = new Map(baseClusters.map((c) => [c.projectId, c]));
  const baseGroupById = new Map(baseGroups.map((g) => [g.id, g]));

  const getClusterSlots = (cluster: DisambiguatedCluster): IdentitySlots[] =>
    cluster.actualSpans.map(
      (s) => identitySlotsBySpanId[s.spanId] ?? extractIdentitySlots(s, slotContext),
    );
  const getPrimarySlots = (cluster: DisambiguatedCluster): IdentitySlots =>
    getClusterSlots(cluster)[0] ?? extractIdentitySlots(cluster.canonicalName, slotContext);

  interface DraftCandidate {
    entityIds: string[];
    planBridgeSpans: RawWorkItem[];
    recommendedCanonicalName: string;
    recommendedShortCode?: string;
    confidence: number;
    highConfidencePrecheck: boolean;
    isAmbiguousCompetingAnchor: boolean;
    competingGroupKey?: string;
    matchKinds: Set<ProperNameCandidateMatchKind>;
    rationales: string[];
    conflictReasons: string[];
  }

  const draftCandidates: DraftCandidate[] = [];
  const coveredEntityKeySet = new Set<string>();
  const coveredPairSet = new Set<string>();

  const sortEntityIds = (ids: Iterable<string>): string[] =>
    Array.from(new Set(ids)).sort(
      (a, b) => (baseClusterOrder.get(a) ?? 0) - (baseClusterOrder.get(b) ?? 0),
    );
  const markCoveredPairs = (ids: ReadonlyArray<string>): void => {
    for (let i = 0; i < ids.length; i++) {
      for (let j = i + 1; j < ids.length; j++) {
        coveredPairSet.add(makeCanonicalSpanPairKey(ids[i], ids[j]));
      }
    }
  };
  const isPairAlreadyCovered = (idA: string, idB: string): boolean =>
    coveredPairSet.has(makeCanonicalSpanPairKey(idA, idB));

  const properClusters = baseClusters.filter((c) => baseGroupById.get(c.projectId)?.isProperName);

  // Generator A: 领域词干族候选（domain_family_alias），受 O(k^2) checkGroupIdentityConflict 与多锚点竞争严格把关
  for (const rule of DOMAIN_FAMILY_RULES) {
    const matched = properClusters.filter(
      (c) => baseGroupById.get(c.projectId)?.familyRule?.familyKey === rule.familyKey,
    );
    if (matched.length < 2) continue;

    const wholeFamilyConflict = checkGroupIdentityConflict(
      matched.flatMap(getClusterSlots),
    ).conflict;

    const candidateSubgroups: DisambiguatedCluster[][] = [];
    if (!wholeFamilyConflict) {
      candidateSubgroups.push(matched);
    } else {
      // 家族内存在硬冲突锚点（如 23医养康 vs 24医养康 + 无年份医养康）：按兼容边逐对生成候选，交由全局竞争锚点消解，严禁按月序贪心吞并
      for (let i = 0; i < matched.length; i += 1) {
        for (let j = i + 1; j < matched.length; j += 1) {
          const pairSlots = [...getClusterSlots(matched[i]), ...getClusterSlots(matched[j])];
          if (!checkGroupIdentityConflict(pairSlots).conflict) {
            candidateSubgroups.push([matched[i], matched[j]]);
          }
        }
      }
    }

    for (const sg of candidateSubgroups) {
      if (sg.length < 2) continue;
      const entityIds = sortEntityIds(sg.map((c) => c.projectId));
      const key = entityIds.join('|');
      if (coveredEntityKeySet.has(key)) continue;

      const familyPlans = planFeatures
        .filter((pf) => {
          if (matchDomainFamily(pf, DOMAIN_FAMILY_RULES)?.familyKey !== rule.familyKey) {
            return false;
          }
          const pSlots = identitySlotsBySpanId[pf.item.spanId];
          return !checkGroupIdentityConflict([...sg.flatMap(getClusterSlots), pSlots]).conflict;
        })
        .map((pf) => pf.item);

      for (const pItem of familyPlans) {
        const alreadyAttached = sg.some((c) =>
          c.planBridgeSpans.some((ps) => ps.spanId === pItem.spanId),
        );
        if (!alreadyAttached) {
          sg[sg.length - 1].planBridgeSpans = sortSpansDeterministically([
            ...sg[sg.length - 1].planBridgeSpans,
            pItem,
          ]);
        }
      }

      const matchKinds = new Set<ProperNameCandidateMatchKind>(['domain_family_alias']);
      if (familyPlans.length > 0) {
        matchKinds.add('plan_bridge');
      }
      if (
        rule.shortCode &&
        sg.filter((c) =>
          getClusterSlots(c).some((sl) => sl.distinctiveEnglishCodes.includes(rule.shortCode!)),
        ).length >= 2
      ) {
        matchKinds.add('english_code_alias');
      }

      const repForSubgroup = wholeFamilyConflict
        ? pickBestCanonicalNameFromClusters(sg, identitySlotsBySpanId, { preferYeared: true })
        : { canonicalName: rule.canonicalName, shortCode: rule.shortCode };

      coveredEntityKeySet.add(key);
      markCoveredPairs(entityIds);
      draftCandidates.push({
        entityIds,
        planBridgeSpans: familyPlans,
        recommendedCanonicalName: repForSubgroup.canonicalName,
        recommendedShortCode: repForSubgroup.shortCode ?? rule.shortCode,
        confidence: rule.confidence,
        highConfidencePrecheck: true,
        isAmbiguousCompetingAnchor: false,
        matchKinds,
        rationales: [`命中领域专名演进词干族「${repForSubgroup.canonicalName}」且成员间零硬冲突`],
        conflictReasons: [],
      });
    }
  }

  // Generator B: 规范化全等专名与有区分度英文代号别名（exact_normalized_proper_name / english_code_alias）
  for (let i = 0; i < properClusters.length; i++) {
    for (let j = i + 1; j < properClusters.length; j++) {
      const cA = properClusters[i];
      const cB = properClusters[j];
      if (isPairAlreadyCovered(cA.projectId, cB.projectId)) continue;

      const slotsA = getPrimarySlots(cA);
      const slotsB = getPrimarySlots(cB);
      const combinedSlots = [...getClusterSlots(cA), ...getClusterSlots(cB)];
      if (checkGroupIdentityConflict(combinedSlots).conflict) continue;
      if (detectCoreAntonymDifference(slotsA.strippedStem, slotsB.strippedStem)) continue;

      const scopeConflict =
        slotsA.scopeSuffix !== undefined &&
        slotsB.scopeSuffix !== undefined &&
        slotsA.scopeSuffix !== slotsB.scopeSuffix;
      if (scopeConflict) continue;

      const compactStemA = slotsA.strippedStem.replace(/[-_\s]+/g, '');
      const compactStemB = slotsB.strippedStem.replace(/[-_\s]+/g, '');
      const sameYearState =
        (slotsA.projectYears.length === 0 && slotsB.projectYears.length === 0) ||
        (slotsA.projectYears.length > 0 &&
          slotsB.projectYears.length > 0 &&
          slotsA.projectYears.some((y) => slotsB.projectYears.includes(y)));

      const isExactNormalized =
        compactStemA.length >= 2 &&
        compactStemA === compactStemB &&
        sameYearState &&
        slotsA.scopeSuffix === slotsB.scopeSuffix;

      const sharedStrictEng = slotsA.distinctiveEnglishCodes.find(
        (code) =>
          !/^(?:swg26|nqi)$/i.test(code) &&
          slotsB.distinctiveEnglishCodes.some((cb) => cb.toLowerCase() === code.toLowerCase()),
      );

      if (!isExactNormalized && !sharedStrictEng) continue;

      let englishCodeCoreAligned = false;
      if (!isExactNormalized && sharedStrictEng) {
        const stripEngAndDecor = (stem: string): string =>
          stem
            .replace(
              new RegExp(sharedStrictEng.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'),
              '',
            )
            .replace(/[^A-Za-z0-9\u4e00-\u9fa5]+/gu, '')
            .replace(/(?:系统|平台|软件|项目|课题|专项)$/u, '');
        const coreA = stripEngAndDecor(compactStemA);
        const coreB = stripEngAndDecor(compactStemB);
        englishCodeCoreAligned =
          coreA.length === 0 ||
          coreB.length === 0 ||
          coreA === coreB ||
          (coreA.length >= 2 &&
            coreB.length >= 2 &&
            (coreA.includes(coreB) || coreB.includes(coreA)));

        // 若双方去除共同缩写后的中文核心词完全无交集（如 PCCT专题调研报告 vs PCCT球管热设计仿真），不生成合并候选
        if (!englishCodeCoreAligned) {
          let hasChineseBigramOverlap = false;
          for (let k = 0; k + 2 <= coreA.length; k += 1) {
            const bg = coreA.slice(k, k + 2);
            if (/^[\u4e00-\u9fa5]{2}$/u.test(bg) && coreB.includes(bg)) {
              hasChineseBigramOverlap = true;
              break;
            }
          }
          if (!hasChineseBigramOverlap) {
            continue;
          }
        }
      }

      const entityIds = sortEntityIds([cA.projectId, cB.projectId]);
      const key = entityIds.join('|');
      if (coveredEntityKeySet.has(key)) continue;

      const matchKinds = new Set<ProperNameCandidateMatchKind>();
      if (isExactNormalized) matchKinds.add('exact_normalized_proper_name');
      if (sharedStrictEng) matchKinds.add('english_code_alias');

      const bestRep = pickBestCanonicalNameFromClusters([cA, cB], identitySlotsBySpanId, {
        preferYeared: slotsA.projectYears.length > 0 || slotsB.projectYears.length > 0,
        preferEnglishCanonical: sharedStrictEng,
      });

      const allowHighConfidence = isExactNormalized || englishCodeCoreAligned;

      coveredEntityKeySet.add(key);
      markCoveredPairs(entityIds);
      draftCandidates.push({
        entityIds,
        planBridgeSpans: [],
        recommendedCanonicalName: bestRep.canonicalName,
        recommendedShortCode: bestRep.shortCode,
        confidence: isExactNormalized ? 0.98 : allowHighConfidence ? 0.94 : 0.68,
        highConfidencePrecheck: allowHighConfidence,
        isAmbiguousCompetingAnchor: false,
        matchKinds,
        rationales: [
          isExactNormalized
            ? `规范化专名词干一致（${cA.canonicalName} / ${cB.canonicalName}）`
            : allowHighConfidence
              ? `共享明确系统英文代号「${sharedStrictEng}」且核心词干一致`
              : `共享英文缩写「${sharedStrictEng}」但业务表述不同，仅供人工核对`,
        ],
        conflictReasons: [],
      });
    }
  }

  // Generator C: 立项年份锚点补全与多锚点竞争保护（year_anchor_completion，§4.3.7 & E01）
  const yearedClusters = properClusters.filter((c) => getPrimarySlots(c).projectYears.length > 0);
  const yearlessClusters = properClusters.filter(
    (c) => getPrimarySlots(c).projectYears.length === 0,
  );

  for (const uCluster of yearlessClusters) {
    const uSlots = getPrimarySlots(uCluster);
    const uCompactStem = uSlots.strippedStem.replace(/[-_\s]+/g, '');
    if (uCompactStem.length < 2) continue;

    const anchorsByYear = new Map<string, DisambiguatedCluster[]>();
    for (const yCluster of yearedClusters) {
      const ySlots = getPrimarySlots(yCluster);
      const yCompactStem = ySlots.strippedStem.replace(/[-_\s]+/g, '');
      if (yCompactStem !== uCompactStem) continue;
      if (detectCoreAntonymDifference(uCompactStem, yCompactStem)) continue;
      if (
        checkGroupIdentityConflict([...getClusterSlots(uCluster), ...getClusterSlots(yCluster)])
          .conflict
      ) {
        continue;
      }
      for (const yr of ySlots.projectYears) {
        const list = anchorsByYear.get(yr) ?? [];
        list.push(yCluster);
        anchorsByYear.set(yr, list);
      }
    }

    const matchingYears = Array.from(anchorsByYear.keys()).sort();
    if (matchingYears.length === 0) continue;

    if (matchingYears.length === 1) {
      const yr = matchingYears[0];
      const anchorGroup = anchorsByYear.get(yr)!;
      const anchorRepPick = pickBestCanonicalNameFromClusters(anchorGroup, identitySlotsBySpanId, {
        preferYeared: true,
      });
      const anchorRepCluster =
        anchorGroup.find((c) => c.canonicalName === anchorRepPick.canonicalName) ?? anchorGroup[0];
      if (isPairAlreadyCovered(anchorRepCluster.projectId, uCluster.projectId)) continue;

      const anchorSlots = getPrimarySlots(anchorRepCluster);
      const scopeMismatch =
        uSlots.scopeSuffix !== undefined &&
        anchorSlots.scopeSuffix !== undefined &&
        uSlots.scopeSuffix !== anchorSlots.scopeSuffix;

      const entityIds = sortEntityIds([anchorRepCluster.projectId, uCluster.projectId]);
      const key = entityIds.join('|');
      if (coveredEntityKeySet.has(key)) continue;

      coveredEntityKeySet.add(key);
      markCoveredPairs(entityIds);
      draftCandidates.push({
        entityIds,
        planBridgeSpans: [],
        recommendedCanonicalName: anchorRepPick.canonicalName,
        recommendedShortCode: anchorRepPick.shortCode ?? anchorRepPick.canonicalName,
        confidence: scopeMismatch ? 0.72 : 0.96,
        highConfidencePrecheck: !scopeMismatch,
        isAmbiguousCompetingAnchor: false,
        matchKinds: new Set(['year_anchor_completion']),
        rationales: [
          `无年份专名「${uCluster.canonicalName}」唯一命中 ${yr} 年立项锚点「${anchorRepPick.canonicalName}」`,
        ],
        conflictReasons: scopeMismatch
          ? [`业务范围后缀差异（${uSlots.scopeSuffix} vs ${anchorSlots.scopeSuffix}）`]
          : [],
      });
    } else {
      const competingGroupKey = `competing_year:${uCluster.projectId}`;
      for (const yr of matchingYears) {
        const anchorGroup = anchorsByYear.get(yr)!;
        const anchorRepPick = pickBestCanonicalNameFromClusters(
          anchorGroup,
          identitySlotsBySpanId,
          { preferYeared: true },
        );
        const anchorRepCluster =
          anchorGroup.find((c) => c.canonicalName === anchorRepPick.canonicalName) ??
          anchorGroup[0];
        const entityIds = sortEntityIds([anchorRepCluster.projectId, uCluster.projectId]);
        const key = `${entityIds.join('|')}:${yr}`;
        if (coveredEntityKeySet.has(key)) continue;
        coveredEntityKeySet.add(key);
        markCoveredPairs(entityIds);

        draftCandidates.push({
          entityIds,
          planBridgeSpans: [],
          recommendedCanonicalName: anchorRepPick.canonicalName,
          recommendedShortCode: anchorRepPick.shortCode ?? anchorRepPick.canonicalName,
          confidence: 0.55,
          highConfidencePrecheck: false,
          isAmbiguousCompetingAnchor: true,
          competingGroupKey,
          matchKinds: new Set(['year_anchor_completion']),
          rationales: [
            `无年份专名「${uCluster.canonicalName}」同时命中 ${matchingYears.join('、')} 两个互斥立项年份锚点，保留歧义供人工核定`,
          ],
          conflictReasons: [
            `无年份名称「${uCluster.canonicalName}」同时命中 ${matchingYears.join(' 与 ')} 互斥年份锚点`,
          ],
        });
      }
    }
  }

  // Generator D: 下月计划跨月别名桥接（plan_bridge / Signal C）
  for (const pFeat of planFeatures) {
    const planMonth = pFeat.item.month;
    if (isCompoundMultiProjectPlan(pFeat.item.cleanedText)) continue;
    const pSlots = identitySlotsBySpanId[pFeat.item.spanId];

    const earlyMatches: Array<{ cluster: DisambiguatedCluster; score: number }> = [];
    const nextMatches: Array<{ cluster: DisambiguatedCluster; score: number }> = [];

    for (const cl of properClusters) {
      const bg = baseGroupById.get(cl.projectId);
      if (!bg) continue;
      if (checkGroupIdentityConflict([...getClusterSlots(cl), pSlots]).conflict) continue;

      const months = cl.actualSpans.map((s) => s.month);
      const minM = Math.min(...months);
      const maxM = Math.max(...months);
      const affinity = clusterMaxAffinityToPlan(
        toProbeWorkingCluster(bg),
        pFeat,
        idf,
        DOMAIN_FAMILY_RULES,
      );
      if (affinity < 0.36) continue;

      if (minM <= planMonth) {
        earlyMatches.push({ cluster: cl, score: affinity });
      }
      if (maxM >= planMonth + 1 && minM >= planMonth + 1 && minM <= planMonth + 2) {
        nextMatches.push({ cluster: cl, score: affinity });
      }
    }

    earlyMatches.sort((a, b) => b.score - a.score);
    nextMatches.sort((a, b) => b.score - a.score);

    if (earlyMatches.length === 1 && nextMatches.length === 1) {
      const earlyC = earlyMatches[0].cluster;
      const nextC = nextMatches[0].cluster;
      if (earlyC.projectId === nextC.projectId) continue;

      const earlyMonths = new Set(earlyC.actualSpans.map((s) => s.month));
      if (nextC.actualSpans.some((s) => earlyMonths.has(s.month))) continue;

      const earlyFam = baseGroupById.get(earlyC.projectId)?.familyRule;
      const nextFam = baseGroupById.get(nextC.projectId)?.familyRule;
      if (earlyFam && nextFam && earlyFam.familyKey !== nextFam.familyKey) continue;

      const combinedSlots = [...getClusterSlots(earlyC), ...getClusterSlots(nextC), pSlots];
      if (checkGroupIdentityConflict(combinedSlots).conflict) continue;

      const slotsEarly = getPrimarySlots(earlyC);
      const slotsNext = getPrimarySlots(nextC);
      if (detectCoreAntonymDifference(slotsEarly.strippedStem, slotsNext.strippedStem)) continue;

      // 防止下月计划在两个并列子句中分别提及两个独立项目而被误判为更名桥接
      const planClauses = cleanSurfaceText(pFeat.item.cleanedText)
        .split(/[，,；;、]/u)
        .map((s) => s.trim().toLowerCase())
        .filter((s) => s.length >= 2);
      if (
        planClauses.length >= 2 &&
        (!earlyFam || !nextFam || earlyFam.familyKey !== nextFam.familyKey) &&
        slotsEarly.strippedStem.length >= 2 &&
        slotsNext.strippedStem.length >= 2 &&
        slotsEarly.strippedStem !== slotsNext.strippedStem &&
        !slotsEarly.strippedStem.includes(slotsNext.strippedStem) &&
        !slotsNext.strippedStem.includes(slotsEarly.strippedStem) &&
        !/更名|升级为|演进为|转为/u.test(pFeat.item.cleanedText)
      ) {
        const earlyClauseHits = planClauses.filter((cl) => cl.includes(slotsEarly.strippedStem));
        const nextClauseHits = planClauses.filter((cl) => cl.includes(slotsNext.strippedStem));
        const mentionedInDisjointClauses =
          earlyClauseHits.length > 0 &&
          nextClauseHits.length > 0 &&
          !earlyClauseHits.some((cl) => nextClauseHits.includes(cl));
        if (mentionedInDisjointClauses) {
          continue;
        }
      }

      if (!nextC.planBridgeSpans.some((ps) => ps.spanId === pFeat.item.spanId)) {
        nextC.planBridgeSpans = sortSpansDeterministically([...nextC.planBridgeSpans, pFeat.item]);
      }

      const existingDraft = draftCandidates.find(
        (d) => d.entityIds.includes(earlyC.projectId) && d.entityIds.includes(nextC.projectId),
      );
      if (existingDraft) {
        existingDraft.matchKinds.add('plan_bridge');
        if (!existingDraft.planBridgeSpans.some((ps) => ps.spanId === pFeat.item.spanId)) {
          existingDraft.planBridgeSpans.push(pFeat.item);
        }
        continue;
      }

      const scopeDiff =
        slotsEarly.scopeSuffix !== undefined &&
        slotsNext.scopeSuffix !== undefined &&
        slotsEarly.scopeSuffix !== slotsNext.scopeSuffix;
      const strongPlanCoMention =
        Math.max(earlyMatches[0].score, nextMatches[0].score) >= 0.7 &&
        Math.min(earlyMatches[0].score, nextMatches[0].score) >= 0.45;

      const bridgeConf = Number(
        Math.min(0.86, (earlyMatches[0].score + nextMatches[0].score) / 2).toFixed(2),
      );
      const repPick = pickBestCanonicalNameFromClusters(
        [earlyC, nextC],
        identitySlotsBySpanId,
        { preferLatest: true },
      );
      const entityIds = sortEntityIds([earlyC.projectId, nextC.projectId]);
      const key = entityIds.join('|');
      if (coveredEntityKeySet.has(key)) continue;

      coveredEntityKeySet.add(key);
      markCoveredPairs(entityIds);
      draftCandidates.push({
        entityIds,
        planBridgeSpans: [pFeat.item],
        recommendedCanonicalName: repPick.canonicalName,
        recommendedShortCode: repPick.shortCode,
        confidence: Math.max(0.76, bridgeConf),
        highConfidencePrecheck: strongPlanCoMention && !scopeDiff,
        isAmbiguousCompetingAnchor: false,
        matchKinds: new Set(['plan_bridge']),
        rationales: [
          `经 ${planMonth} 月下月工作计划「${pFeat.leadTitle}」跨月别名桥接（${earlyC.canonicalName} -> ${nextC.canonicalName}）`,
        ],
        conflictReasons: scopeDiff
          ? [`业务范围后缀差异（${slotsEarly.scopeSuffix} vs ${slotsNext.scopeSuffix}）`]
          : [],
      });
    }
  }

  // Generator E: 严格编辑距离与业务范围后缀近似候选（edit_distance_proper_name，§4.3.4 & §4.3.5，绝不自动预勾选）
  for (let i = 0; i < properClusters.length; i++) {
    for (let j = i + 1; j < properClusters.length; j++) {
      const cA = properClusters[i];
      const cB = properClusters[j];
      if (isPairAlreadyCovered(cA.projectId, cB.projectId)) continue;

      const combinedSlots = [...getClusterSlots(cA), ...getClusterSlots(cB)];
      if (checkGroupIdentityConflict(combinedSlots).conflict) continue;

      const slotsA = getPrimarySlots(cA);
      const slotsB = getPrimarySlots(cB);
      const sA = slotsA.strippedStem.replace(/[-_\s]+/g, '');
      const sB = slotsB.strippedStem.replace(/[-_\s]+/g, '');
      if (sA === sB) continue;

      const scopeDiffers =
        slotsA.scopeSuffix !== undefined &&
        slotsB.scopeSuffix !== undefined &&
        slotsA.scopeSuffix !== slotsB.scopeSuffix;
      const rootA = slotsA.scopeSuffix ? sA.slice(0, -slotsA.scopeSuffix.length) : sA;
      const rootB = slotsB.scopeSuffix ? sB.slice(0, -slotsB.scopeSuffix.length) : sB;
      const sameScopeStrippedRoot = scopeDiffers && rootA.length >= 3 && rootA === rootB;

      const dist = levenshteinDistance(sA, sB);
      const passesEditGate =
        (sA.length >= 4 && sB.length >= 4 && dist <= 1) ||
        (sA.length >= 6 &&
          sB.length >= 6 &&
          sA[0] === sB[0] &&
          sA[sA.length - 1] === sB[sB.length - 1] &&
          dist <= 2);

      if (!sameScopeStrippedRoot && !passesEditGate) continue;

      const antonymDiff = detectCoreAntonymDifference(sA, sB);
      const conflictReasons: string[] = [];
      if (scopeDiffers) {
        conflictReasons.push(
          `业务范围后缀差异（${slotsA.scopeSuffix} vs ${slotsB.scopeSuffix}），不能仅凭去后缀自动合并`,
        );
      }
      if (antonymDiff) {
        conflictReasons.push(`核心业务关键字差异（${antonymDiff}），不能仅凭编辑距离自动合并`);
      }

      const repPick = pickBestCanonicalNameFromClusters([cA, cB], identitySlotsBySpanId);
      const entityIds = sortEntityIds([cA.projectId, cB.projectId]);
      const key = entityIds.join('|');
      if (coveredEntityKeySet.has(key)) continue;

      coveredEntityKeySet.add(key);
      markCoveredPairs(entityIds);
      draftCandidates.push({
        entityIds,
        planBridgeSpans: [],
        recommendedCanonicalName: repPick.canonicalName,
        recommendedShortCode: repPick.shortCode,
        confidence: antonymDiff ? 0.45 : scopeDiffers ? 0.68 : 0.74,
        highConfidencePrecheck: false,
        isAmbiguousCompetingAnchor: false,
        matchKinds: new Set(['edit_distance_proper_name']),
        rationales: [
          sameScopeStrippedRoot
            ? `核心词干「${rootA}」相同但业务范围后缀不同（${slotsA.scopeSuffix} vs ${slotsB.scopeSuffix}），仅供人工核对`
            : `专名词干编辑距离为 ${dist}（${cA.canonicalName} / ${cB.canonicalName}），仅供人工核对`,
        ],
        conflictReasons,
      });
    }
  }

  // 全局竞争锚点后置消解（跨 Generator A/B/C/D/E 统一保证 §4.3.7 & E01）：
  // 若任意两个候选共享某无槽位实体 U，但两者的并集触发硬身份冲突（如 23 vs 24、一期 vs 二期），
  // 则两者均设为非预选歧义竞争候选并交叉回填 competingCandidateIds。
  const mutualCompetingIndexMap = new Map<number, Set<number>>();
  for (let i = 0; i < draftCandidates.length; i += 1) {
    for (let j = i + 1; j < draftCandidates.length; j += 1) {
      const dA = draftCandidates[i];
      const dB = draftCandidates[j];
      const sharesEntity = dA.entityIds.some((eid) => dB.entityIds.includes(eid));
      if (!sharesEntity) continue;

      const unionEntityIds = Array.from(new Set([...dA.entityIds, ...dB.entityIds]));
      const unionSlots = unionEntityIds
        .map((eid) => baseClusterById.get(eid))
        .filter((c): c is DisambiguatedCluster => c !== undefined)
        .flatMap(getClusterSlots);
      const conflictCheck = checkGroupIdentityConflict(unionSlots);
      if (!conflictCheck.conflict) continue;

      dA.highConfidencePrecheck = false;
      dA.isAmbiguousCompetingAnchor = true;
      dB.highConfidencePrecheck = false;
      dB.isAmbiguousCompetingAnchor = true;
      for (const reason of conflictCheck.reasons) {
        if (!dA.conflictReasons.includes(reason)) dA.conflictReasons.push(reason);
        if (!dB.conflictReasons.includes(reason)) dB.conflictReasons.push(reason);
      }

      if (!mutualCompetingIndexMap.has(i)) mutualCompetingIndexMap.set(i, new Set());
      if (!mutualCompetingIndexMap.has(j)) mutualCompetingIndexMap.set(j, new Set());
      mutualCompetingIndexMap.get(i)!.add(j);
      mutualCompetingIndexMap.get(j)!.add(i);
    }
  }

  // 组装确定性 ProperNameMergeCandidate[] 并交叉回填 competingCandidateIds
  const usedCandIds = new Set<string>();
  const builtWithGroup: Array<{
    cand: ProperNameMergeCandidate;
    competingGroupKey?: string;
  }> = draftCandidates.map((draft) => {
    const memberClusters = draft.entityIds
      .map((id) => baseClusterById.get(id))
      .filter((c): c is DisambiguatedCluster => c !== undefined);
    const combinedActual = sortSpansDeterministically(
      memberClusters.flatMap((c) => c.actualSpans),
    );
    const planMap = new Map<string, RawWorkItem>();
    for (const c of memberClusters) {
      for (const p of c.planBridgeSpans) planMap.set(p.spanId, p);
    }
    for (const p of draft.planBridgeSpans) {
      planMap.set(p.spanId, p);
    }
    const combinedPlans = sortSpansDeterministically(Array.from(planMap.values()));

    const { primaryCategoryId, observedCategories } = computeCategoriesForCluster(
      combinedActual,
      combinedPlans,
      new Set(combinedPlans.map((p) => p.spanId)),
      monthCategoryCounts,
    );

    const leftLabel = memberClusters[0]?.canonicalName ?? draft.recommendedCanonicalName;
    const rightNames = Array.from(
      new Set(memberClusters.slice(1).map((c) => c.canonicalName)),
    );
    const rightLabel = rightNames.join(' / ') || draft.recommendedCanonicalName;

    const rawCandHash = fnv1aHash6(
      `${draft.entityIds.join('|')}|${draft.recommendedCanonicalName}`,
    );
    let candidateId = `cand_${rawCandHash}`;
    let sfx = 2;
    while (usedCandIds.has(candidateId)) {
      candidateId = `cand_${rawCandHash}_${sfx++}`;
    }
    usedCandIds.add(candidateId);

    const quoteSpans = [...combinedActual.slice(0, 5), ...draft.planBridgeSpans.slice(0, 2)];

    return {
      competingGroupKey: draft.competingGroupKey,
      cand: {
        candidateId,
        entityIds: draft.entityIds,
        memberSpanIds: Array.from(new Set(combinedActual.map((s) => s.spanId))),
        planBridgeSpanIds: Array.from(new Set(combinedPlans.map((p) => p.spanId))),
        leftLabel,
        rightLabel,
        recommendedCanonicalName: draft.recommendedCanonicalName,
        ...(draft.recommendedShortCode
          ? { recommendedShortCode: draft.recommendedShortCode }
          : {}),
        recommendedCategoryId: primaryCategoryId,
        observedCategories,
        confidence: draft.confidence,
        highConfidencePrecheck: draft.highConfidencePrecheck,
        isAmbiguousCompetingAnchor: draft.isAmbiguousCompetingAnchor,
        competingCandidateIds: [],
        matchKinds: Array.from(draft.matchKinds),
        rationale: Array.from(new Set(draft.rationales)).join('；'),
        conflictReasons: [...draft.conflictReasons],
        evidenceQuotes: quoteSpans.slice(0, 6).map(formatSpanQuote),
      },
    };
  });

  builtWithGroup.forEach((item, idx) => {
    const competingSet = new Set<string>();
    if (item.competingGroupKey) {
      for (const other of builtWithGroup) {
        if (
          other.competingGroupKey === item.competingGroupKey &&
          other.cand.candidateId !== item.cand.candidateId
        ) {
          competingSet.add(other.cand.candidateId);
        }
      }
    }
    const extraPeers = mutualCompetingIndexMap.get(idx);
    if (extraPeers) {
      for (const peerIdx of extraPeers) {
        const peerId = builtWithGroup[peerIdx]?.cand.candidateId;
        if (peerId && peerId !== item.cand.candidateId) {
          competingSet.add(peerId);
        }
      }
    }
    item.cand.competingCandidateIds = Array.from(competingSet);
  });

  const candidates = builtWithGroup.map((x) => x.cand);
  const { arbitrations: anomalyArbitrations, discardedSpanIds } = buildAnomalyArbitrations(
    bundle,
    anomalies,
    discardedItems,
  );
  const clusterArbitrations = buildClusterArbitrations(baseClusters);

  return {
    baseClusters,
    candidates,
    identitySlotsBySpanId,
    discardedSpanIds,
    arbitrations: [...anomalyArbitrations, ...clusterArbitrations],
  };
}

export function adoptRecommendedDisambiguationCandidates(
  result: DisambiguationResult,
  options?: {
    candidateIds?: ReadonlyArray<string>;
    cannotLinkPairs?: ReadonlyArray<string>;
  },
): DisambiguationResult {
  let clusters = result.clusters.map(cloneCluster);
  const allCandidates = result.mergeCandidates ?? [];
  const slotsMap: Record<SourceSpanId, IdentitySlots> = {
    ...(result.identitySlotsBySpanId ?? {}),
  };

  const getSpanSlots = (span: RawWorkItem): IdentitySlots => {
    if (!slotsMap[span.spanId]) {
      slotsMap[span.spanId] = extractIdentitySlots(span);
    }
    return slotsMap[span.spanId];
  };

  const cannotLinkSet = new Set<string>();
  for (const rawPair of options?.cannotLinkPairs ?? []) {
    const parts = rawPair.split('::');
    if (parts.length === 2 && parts[0] && parts[1]) {
      cannotLinkSet.add(makeCanonicalSpanPairKey(parts[0], parts[1]));
    }
  }

  const explicitIdSet =
    options?.candidateIds !== undefined ? new Set(options.candidateIds) : null;
  const targetCandidates =
    explicitIdSet !== null
      ? allCandidates.filter((c) => explicitIdSet.has(c.candidateId))
      : allCandidates.filter(
          (c) => c.highConfidencePrecheck && !c.isAmbiguousCompetingAnchor,
        );

  const selectedCandidateIdSet = new Set(targetCandidates.map((c) => c.candidateId));
  const redirectMap = new Map<string, string>();
  const appliedCandidateIds = new Set<string>();

  const monthCategoryCounts = new Map<string, number>();
  for (const cl of clusters) {
    for (const s of cl.actualSpans) {
      const k = `${s.month}:${s.categoryId}`;
      monthCategoryCounts.set(k, (monthCategoryCounts.get(k) ?? 0) + 1);
    }
  }

  for (const cand of targetCandidates) {
    // 1. 互斥竞争候选保护：不可同时采纳或先后叠加两个互斥候选
    const hasCompetingConflict = cand.competingCandidateIds.some(
      (compId) => appliedCandidateIds.has(compId) || selectedCandidateIdSet.has(compId),
    );
    if (hasCompetingConflict) {
      continue;
    }

    // 2. 解析当前存活的目标实体簇
    const resolvedIds = Array.from(
      new Set(
        cand.entityIds
          .map((eid) => resolveRedirectId(eid, redirectMap))
          .filter((eid) => clusters.some((c) => c.projectId === eid)),
      ),
    );
    let sourceClusters = resolvedIds
      .map((eid) => clusters.find((c) => c.projectId === eid))
      .filter((c): c is DisambiguatedCluster => c !== undefined);

    if (sourceClusters.length < 2 && cand.memberSpanIds.length > 0) {
      const memberSet = new Set(cand.memberSpanIds);
      sourceClusters = clusters.filter((c) =>
        c.actualSpans.some((s) => memberSet.has(s.spanId)),
      );
    }
    if (sourceClusters.length < 2) {
      continue;
    }

    // 3. cannotLinkPairs 禁止重并边校验
    let blockedByCannotLink = false;
    for (let i = 0; i < sourceClusters.length && !blockedByCannotLink; i++) {
      for (let j = i + 1; j < sourceClusters.length && !blockedByCannotLink; j++) {
        for (const sA of sourceClusters[i].actualSpans) {
          for (const sB of sourceClusters[j].actualSpans) {
            if (cannotLinkSet.has(makeCanonicalSpanPairKey(sA.spanId, sB.spanId))) {
              blockedByCannotLink = true;
              break;
            }
          }
          if (blockedByCannotLink) break;
        }
      }
    }
    if (blockedByCannotLink) {
      continue;
    }

    // 4. 全成员 O(k^2) checkGroupIdentityConflict 硬冲突守卫
    const combinedActualSpans = sortSpansDeterministically(
      Array.from(
        new Map(
          sourceClusters.flatMap((c) => c.actualSpans).map((s) => [s.spanId, s]),
        ).values(),
      ),
    );
    const combinedSlots = combinedActualSpans.map(getSpanSlots);
    if (checkGroupIdentityConflict(combinedSlots).conflict) {
      continue;
    }

    // 5. 执行合并
    const anchor = sourceClusters[0];
    const removedIds = new Set(sourceClusters.slice(1).map((c) => c.projectId));
    for (const rid of removedIds) {
      redirectMap.set(rid, anchor.projectId);
    }

    const planMap = new Map<string, RawWorkItem>();
    const aliasSet = new Set<string>();
    for (const sc of sourceClusters) {
      aliasSet.add(sc.canonicalName);
      for (const al of sc.aliases) aliasSet.add(al);
      for (const p of sc.planBridgeSpans) planMap.set(p.spanId, p);
    }
    const combinedPlans = sortSpansDeterministically(Array.from(planMap.values()));

    const { primaryCategoryId, observedCategories } = computeCategoriesForCluster(
      combinedActualSpans,
      combinedPlans,
      new Set(combinedPlans.map((p) => p.spanId)),
      monthCategoryCounts,
    );

    anchor.canonicalName = cand.recommendedCanonicalName;
    anchor.shortCode =
      cand.recommendedShortCode ??
      sourceClusters.map((c) => c.shortCode).find((s) => s !== undefined);
    anchor.aliases = Array.from(aliasSet);
    anchor.actualSpans = combinedActualSpans;
    anchor.planBridgeSpans = combinedPlans;
    anchor.primaryCategoryId = primaryCategoryId;
    anchor.observedCategories = observedCategories;
    anchor.confidence = cand.confidence;
    const preservedNotes = sourceClusters
      .flatMap((c) => c.mergeRationale.split('；'))
      .filter((r) => r.includes('年度考核表延续项目基线'));
    anchor.mergeRationale = Array.from(new Set([cand.rationale, ...preservedNotes])).join('；');

    clusters = clusters.filter((c) => !removedIds.has(c.projectId));
    appliedCandidateIds.add(cand.candidateId);
  }

  // 重新按最早月份排序并为已合并簇重算内容稳定 projectId 与原型裂变 1-to-N DAG
  clusters.sort((a, b) => {
    const minA = Math.min(...a.actualSpans.map((s) => s.month));
    const minB = Math.min(...b.actualSpans.map((s) => s.month));
    if (minA !== minB) return minA - minB;
    const catA = a.actualSpans[0]?.categoryId ?? 8;
    const catB = b.actualSpans[0]?.categoryId ?? 8;
    if (catA !== catB) return catA - catB;
    return (a.actualSpans[0]?.spanId ?? '').localeCompare(b.actualSpans[0]?.spanId ?? '');
  });

  const usedFinalIds = new Set<string>();
  for (const cl of clusters) {
    const clSlots = cl.actualSpans.map(getSpanSlots);
    const isProper = clSlots.some((sl) => sl.isProperName);
    const matchedFam = isProper
      ? inferClusterDomainFamily(cl, DOMAIN_FAMILY_RULES)
      : undefined;
    const familyKey =
      matchedFam && cl.canonicalName === matchedFam.canonicalName
        ? matchedFam.familyKey
        : undefined;
    cl.projectId = computeContentStableProjectId(
      {
        canonicalName: cl.canonicalName,
        shortCode: cl.shortCode,
        familyKey,
        isProperName: isProper,
        actualSpans: cl.actualSpans,
      },
      usedFinalIds,
    );
  }

  applyPrototypeFissionDagOnClusters(clusters, DOMAIN_FAMILY_RULES);

  const preservedAnomalyArbs = result.arbitrations
    .filter((a) => a.kind !== 'CATEGORY_DRIFT' && a.kind !== 'ENTITY_MERGE')
    .map(cloneArbitration);
  const refreshedClusterArbs = buildClusterArbitrations(clusters);

  return {
    clusters,
    baseClusters: (result.baseClusters ?? result.clusters).map(cloneCluster),
    mergeCandidates: result.mergeCandidates ? [...result.mergeCandidates] : [],
    identitySlotsBySpanId: slotsMap,
    discardedSpanIds: [...result.discardedSpanIds],
    arbitrations: [...preservedAnomalyArbs, ...refreshedClusterArbs],
  };
}

export function disambiguateProjects(
  bundle: IngestionBundle,
  priorBaseline?: PriorDocxBaseline | null,
  options?: {
    adoptHighConfidence?: boolean;
  },
): DisambiguationResult {
  const detected = detectNearDuplicateProperNames(bundle, priorBaseline);
  const baseResult: DisambiguationResult = {
    clusters: detected.baseClusters,
    baseClusters: detected.baseClusters.map(cloneCluster),
    mergeCandidates: detected.candidates,
    identitySlotsBySpanId: detected.identitySlotsBySpanId,
    discardedSpanIds: detected.discardedSpanIds,
    arbitrations: detected.arbitrations,
  };
  if (options?.adoptHighConfidence) {
    return adoptRecommendedDisambiguationCandidates(baseResult);
  }
  return baseResult;
}

// ============================================================================
// 6. Worker / LLM 第二层结构化补丁无损合并（纯函数，保证不可变与无环 DAG）
// ============================================================================

function cloneCluster(c: DisambiguatedCluster): DisambiguatedCluster {
  return {
    ...c,
    aliases: [...c.aliases],
    observedCategories: [...c.observedCategories],
    childProjectIds: [...c.childProjectIds],
    actualSpans: [...c.actualSpans],
    planBridgeSpans: [...c.planBridgeSpans],
  };
}

function cloneArbitration(a: ArbitrationItem): ArbitrationItem {
  return {
    ...a,
    evidenceSpans: [...a.evidenceSpans],
    evidenceQuotes: [...a.evidenceQuotes],
    options: a.options.map((o) => ({ ...o, payload: { ...o.payload } })),
  };
}

function resolveRedirectId(id: string, redirectMap: Map<string, string>): string {
  let curr = id;
  const visited = new Set<string>();
  while (redirectMap.has(curr) && !visited.has(curr)) {
    visited.add(curr);
    curr = redirectMap.get(curr)!;
  }
  return curr;
}

function wouldIntroduceCycle(
  parentId: string,
  childId: string,
  clusterMap: Map<string, DisambiguatedCluster>,
): boolean {
  if (parentId === childId) return true;
  let cursor: string | undefined = parentId;
  const visited = new Set<string>();
  while (cursor && !visited.has(cursor)) {
    if (cursor === childId) return true;
    visited.add(cursor);
    cursor = clusterMap.get(cursor)?.parentProjectId;
  }
  return false;
}

export function applyLlmDisambiguationPatch(
  base: DisambiguationResult,
  patch: DisambiguationPatchInput,
): DisambiguationResult {
  let clusters = base.clusters.map(cloneCluster);
  const redirectMap = new Map<string, string>();

  if (patch.merges && patch.merges.length > 0) {
    for (const merge of patch.merges) {
      const mergeExtra = merge as {
        anchorSpanIds?: string[];
        sourceAnchorSpanIds?: Record<string, string[]> | string[][];
        canonicalName?: string;
      };
      const resolvedByIndex: Array<string | null> = new Array(
        merge.sourceProjectIds.length,
      ).fill(null);
      const claimedIds = new Set<string>();
      const pendingSlots: Array<{ rawId: string; redirectedId: string; index: number }> = [];

      for (let idx = 0; idx < merge.sourceProjectIds.length; idx++) {
        const rawId = merge.sourceProjectIds[idx];
        const redirectedId = resolveRedirectId(rawId, redirectMap);
        if (clusters.some((c) => c.projectId === redirectedId)) {
          claimedIds.add(redirectedId);
          resolvedByIndex[idx] = redirectedId;
        } else {
          pendingSlots.push({ rawId, redirectedId, index: idx });
        }
      }

      for (const slot of pendingSlots) {
        let perSourceSpans: string[] | undefined;
        if (Array.isArray(mergeExtra.sourceAnchorSpanIds)) {
          perSourceSpans = mergeExtra.sourceAnchorSpanIds[slot.index];
        } else if (
          mergeExtra.sourceAnchorSpanIds &&
          typeof mergeExtra.sourceAnchorSpanIds === 'object'
        ) {
          perSourceSpans = mergeExtra.sourceAnchorSpanIds[slot.rawId];
        }
        const candidateAnchorSpans = perSourceSpans ?? mergeExtra.anchorSpanIds;
        const candidateCanonicalName =
          merge.sourceProjectIds.length === 1 ? mergeExtra.canonicalName : undefined;

        if (
          (candidateAnchorSpans && candidateAnchorSpans.length > 0) ||
          candidateCanonicalName
        ) {
          const unclaimedClusters = clusters.filter((c) => !claimedIds.has(c.projectId));
          const fallbackResolved = resolveClusterProjectId(unclaimedClusters, {
            projectId: slot.redirectedId,
            anchorSpanIds: candidateAnchorSpans,
            canonicalName: candidateCanonicalName,
          });
          if (fallbackResolved) {
            const finalId = resolveRedirectId(fallbackResolved, redirectMap);
            if (clusters.some((c) => c.projectId === finalId)) {
              if (slot.rawId !== finalId) {
                redirectMap.set(slot.rawId, finalId);
              }
              claimedIds.add(finalId);
              resolvedByIndex[slot.index] = finalId;
            }
          }
        }
      }

      const resolvedSourceIds = Array.from(
        new Set(resolvedByIndex.filter((id): id is string => id !== null)),
      );
      const sourceClusters = resolvedSourceIds
        .map((id) => clusters.find((c) => c.projectId === id))
        .filter((c): c is DisambiguatedCluster => c !== undefined);

      if (sourceClusters.length === 0) continue;

      const anchor = sourceClusters[0];
      if (sourceClusters.length === 1) {
        if (!anchor.aliases.includes(anchor.canonicalName)) {
          anchor.aliases.push(anchor.canonicalName);
        }
        anchor.canonicalName = merge.targetCanonicalName;
        if (merge.shortCode !== undefined) anchor.shortCode = merge.shortCode;
        if (merge.primaryCategoryId !== undefined) {
          anchor.primaryCategoryId = merge.primaryCategoryId;
          if (!anchor.observedCategories.includes(merge.primaryCategoryId)) {
            anchor.observedCategories = [
              ...anchor.observedCategories,
              merge.primaryCategoryId,
            ].sort((a, b) => a - b) as ITEICategoryId[];
          }
        }
        anchor.mergeRationale = `${anchor.mergeRationale}；${merge.rationale}`;
        continue;
      }

      const mergedIds = new Set(sourceClusters.map((c) => c.projectId));
      for (const sc of sourceClusters.slice(1)) {
        redirectMap.set(sc.projectId, anchor.projectId);
      }

      const actualMap = new Map<string, RawWorkItem>();
      const planMap = new Map<string, RawWorkItem>();
      const aliasSet = new Set<string>();
      const obsCats = new Set<ITEICategoryId>();
      const childSet = new Set<string>();

      for (const sc of sourceClusters) {
        aliasSet.add(sc.canonicalName);
        for (const al of sc.aliases) aliasSet.add(al);
        for (const cat of sc.observedCategories) obsCats.add(cat);
        for (const s of sc.actualSpans) actualMap.set(s.spanId, s);
        for (const p of sc.planBridgeSpans) planMap.set(p.spanId, p);
        for (const cid of sc.childProjectIds) {
          if (!mergedIds.has(cid)) childSet.add(cid);
        }
      }

      const combinedActual = sortSpansDeterministically(Array.from(actualMap.values()));
      const combinedPlan = sortSpansDeterministically(Array.from(planMap.values()));
      const monthCatCounts = new Map<string, number>();
      for (const s of combinedActual) {
        const k = `${s.month}:${s.categoryId}`;
        monthCatCounts.set(k, (monthCatCounts.get(k) ?? 0) + 1);
      }
      const computedCats = computeCategoriesForCluster(
        combinedActual,
        combinedPlan,
        new Set(combinedPlan.map((p) => p.spanId)),
        monthCatCounts,
      );

      if (merge.primaryCategoryId !== undefined) {
        obsCats.add(merge.primaryCategoryId);
      }
      for (const c of computedCats.observedCategories) {
        obsCats.add(c);
      }

      const inheritedParent = sourceClusters
        .map((c) => c.parentProjectId)
        .find((pid) => pid !== undefined && !mergedIds.has(pid));

      anchor.canonicalName = merge.targetCanonicalName;
      anchor.shortCode =
        merge.shortCode ?? sourceClusters.map((c) => c.shortCode).find((s) => s !== undefined);
      anchor.aliases = Array.from(aliasSet);
      anchor.actualSpans = combinedActual;
      anchor.planBridgeSpans = combinedPlan;
      anchor.observedCategories = Array.from(obsCats).sort((a, b) => a - b) as ITEICategoryId[];
      anchor.primaryCategoryId = merge.primaryCategoryId ?? computedCats.primaryCategoryId;
      anchor.parentProjectId = inheritedParent;
      anchor.childProjectIds = Array.from(childSet);
      anchor.confidence = Math.max(...sourceClusters.map((c) => c.confidence), 0.95);
      anchor.mergeRationale = `${anchor.mergeRationale}；${merge.rationale}`;

      const removedIds = new Set(sourceClusters.slice(1).map((c) => c.projectId));
      clusters = clusters.filter((c) => !removedIds.has(c.projectId));

      for (const c of clusters) {
        if (c.parentProjectId && removedIds.has(c.parentProjectId)) {
          c.parentProjectId = c.projectId === anchor.projectId ? undefined : anchor.projectId;
        }
        c.childProjectIds = Array.from(
          new Set(
            c.childProjectIds
              .map((cid) => resolveRedirectId(cid, redirectMap))
              .filter((cid) => cid !== c.projectId),
          ),
        );
      }
    }
  }

  if (patch.renames && patch.renames.length > 0) {
    for (const ren of patch.renames) {
      const renExtra = ren as {
        anchorSpanIds?: string[];
        previousCanonicalName?: string;
      };
      let targetId = resolveRedirectId(ren.projectId, redirectMap);
      let target = clusters.find((c) => c.projectId === targetId);
      if (
        !target &&
        ((renExtra.anchorSpanIds && renExtra.anchorSpanIds.length > 0) ||
          renExtra.previousCanonicalName)
      ) {
        const fallbackResolved = resolveClusterProjectId(clusters, {
          projectId: targetId,
          anchorSpanIds: renExtra.anchorSpanIds,
          canonicalName: renExtra.previousCanonicalName,
        });
        if (fallbackResolved) {
          targetId = resolveRedirectId(fallbackResolved, redirectMap);
          target = clusters.find((c) => c.projectId === targetId);
          if (target && ren.projectId !== target.projectId) {
            redirectMap.set(ren.projectId, target.projectId);
          }
        }
      }
      if (!target) continue;
      if (
        target.canonicalName !== ren.canonicalName &&
        !target.aliases.includes(target.canonicalName)
      ) {
        target.aliases.push(target.canonicalName);
      }
      target.canonicalName = ren.canonicalName;
      if (ren.shortCode !== undefined) {
        target.shortCode = ren.shortCode;
      }
    }
  }

  if (patch.fissions && patch.fissions.length > 0) {
    const clusterMap = new Map(clusters.map((c) => [c.projectId, c]));
    for (const fis of patch.fissions) {
      const fisExtra = fis as {
        anchorSpanIds?: string[];
        parentAnchorSpanIds?: string[];
        childAnchorSpanIds?: Record<string, string[]> | string[][];
        parentCanonicalName?: string;
      };
      let parentId = resolveRedirectId(fis.parentProjectId, redirectMap);
      let parent = clusterMap.get(parentId);
      if (!parent) {
        const parentSpans = fisExtra.parentAnchorSpanIds ?? fisExtra.anchorSpanIds;
        if ((parentSpans && parentSpans.length > 0) || fisExtra.parentCanonicalName) {
          const fallbackParent = resolveClusterProjectId(clusters, {
            projectId: parentId,
            anchorSpanIds: parentSpans,
            canonicalName: fisExtra.parentCanonicalName,
          });
          if (fallbackParent) {
            parentId = resolveRedirectId(fallbackParent, redirectMap);
            parent = clusterMap.get(parentId);
          }
        }
      }
      if (!parent) continue;

      const claimedFissionIds = new Set<string>([parent.projectId]);
      const resolvedChildByIndex: Array<string | null> = new Array(
        fis.childProjectIds.length,
      ).fill(null);
      const pendingChildren: Array<{
        rawChildId: string;
        redirectedChildId: string;
        index: number;
      }> = [];

      for (let idx = 0; idx < fis.childProjectIds.length; idx++) {
        const rawChildId = fis.childProjectIds[idx];
        const redirectedChildId = resolveRedirectId(rawChildId, redirectMap);
        if (clusterMap.has(redirectedChildId)) {
          claimedFissionIds.add(redirectedChildId);
          resolvedChildByIndex[idx] = redirectedChildId;
        } else {
          pendingChildren.push({ rawChildId, redirectedChildId, index: idx });
        }
      }

      for (const slot of pendingChildren) {
        let perChildSpans: string[] | undefined;
        if (Array.isArray(fisExtra.childAnchorSpanIds)) {
          perChildSpans = fisExtra.childAnchorSpanIds[slot.index];
        } else if (
          fisExtra.childAnchorSpanIds &&
          typeof fisExtra.childAnchorSpanIds === 'object'
        ) {
          perChildSpans = fisExtra.childAnchorSpanIds[slot.rawChildId];
        }
        const candidateChildSpans = perChildSpans ?? fisExtra.anchorSpanIds;
        if (candidateChildSpans && candidateChildSpans.length > 0) {
          const unclaimed = clusters.filter((c) => !claimedFissionIds.has(c.projectId));
          const fallbackChild = resolveClusterProjectId(unclaimed, {
            projectId: slot.redirectedChildId,
            anchorSpanIds: candidateChildSpans,
          });
          if (fallbackChild) {
            const finalChildId = resolveRedirectId(fallbackChild, redirectMap);
            if (clusterMap.has(finalChildId) && !claimedFissionIds.has(finalChildId)) {
              claimedFissionIds.add(finalChildId);
              resolvedChildByIndex[slot.index] = finalChildId;
            }
          }
        }
      }

      const resolvedChildIds = Array.from(
        new Set(resolvedChildByIndex.filter((id): id is string => id !== null)),
      );
      for (const childId of resolvedChildIds) {
        const child = clusterMap.get(childId);
        if (!child || wouldIntroduceCycle(parent.projectId, child.projectId, clusterMap)) {
          continue;
        }
        child.parentProjectId = parent.projectId;
        if (!parent.childProjectIds.includes(child.projectId)) {
          parent.childProjectIds.push(child.projectId);
        }
        child.mergeRationale = `${child.mergeRationale}；${fis.rationale}`;
      }
      parent.mergeRationale = `${parent.mergeRationale}；${fis.rationale}`;
    }
  }

  const preservedAnomalyArbs = base.arbitrations
    .filter((a) => a.kind !== 'CATEGORY_DRIFT' && a.kind !== 'ENTITY_MERGE')
    .map(cloneArbitration);

  const prevSelectedByArbId = new Map(
    base.arbitrations.map((a) => [a.id, a.selectedOptionId]),
  );
  const refreshedClusterArbs = buildClusterArbitrations(clusters).map((arb) => {
    const prevSel = prevSelectedByArbId.get(arb.id);
    if (prevSel && arb.options.some((o) => o.optionId === prevSel)) {
      return { ...arb, selectedOptionId: prevSel };
    }
    return arb;
  });

  return {
    clusters,
    ...(base.baseClusters ? { baseClusters: base.baseClusters.map(cloneCluster) } : {}),
    ...(base.mergeCandidates ? { mergeCandidates: [...base.mergeCandidates] } : {}),
    ...(base.identitySlotsBySpanId
      ? { identitySlotsBySpanId: { ...base.identitySlotsBySpanId } }
      : {}),
    discardedSpanIds: [...base.discardedSpanIds],
    arbitrations: [...preservedAnomalyArbs, ...refreshedClusterArbs],
  };
}
