import {
  ITEI_CATEGORY_MAP,
  type ArbitrationItem,
  type ArbitrationOption,
  type DisambiguatedCluster,
  type DisambiguationResult,
  type ITEICategoryId,
  type IngestionAnomaly,
  type IngestionBundle,
  type LlmDisambiguationPatch,
  type PriorDocxBaseline,
  type RawWorkItem,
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
  { pattern: /\bITEI\s*Research\b/i, canonical: 'ITEIResearch' },
  { pattern: /\bITEI\s*Whisper\b/i, canonical: 'ITEIWhisper' },
  { pattern: /\bITEI\s*Draw\b/i, canonical: 'ITEIDraw' },
  { pattern: /\bITEI\s*Canvas\b/i, canonical: 'ITEICanvas' },
  { pattern: /\bITEI\s*Nav\b/i, canonical: 'ITEINav' },
  { pattern: /\bITEI\s*PPT\b/i, canonical: 'ITEIPPT' },
  { pattern: /\bAIPPT\b/i, canonical: 'AIPPT' },
  { pattern: /\b(?:TRL|MRL)\b/i, canonical: 'TRL/MRL' },
  { pattern: /\bPCCT\b/i, canonical: 'PCCT' },
  { pattern: /\bSWG\s*26\b/i, canonical: 'SWG26' },
  { pattern: /\bNQI\b/i, canonical: 'NQI' },
];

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
    matches: ({ item }) => {
      const txt = item.cleanedText;
      if (txt.includes('白皮书')) return false;
      return (
        txt.includes('SWG26标准进度') ||
        (txt.includes('标准管理进度') && txt.includes('石竹玉'))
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
  if (/[，,；;]\s*(?:推进|持续推进|继续推进|完善|开发|开展|跟进)/u.test(cleaned)) {
    const clauses = cleaned.split(/[，,；;]/u).filter((c) => c.trim().length >= 4);
    if (clauses.length >= 2 && clauses.every((c) => /系统|数据库|平台|软件|项目|标准/u.test(c))) {
      return true;
    }
  }
  const sysMentions = cleaned.match(
    /[\u4e00-\u9fa5A-Za-z0-9]{2,10}(?:管理系统|专家库|数据库|指南库)/gu,
  );
  if (sysMentions && new Set(sysMentions).size >= 2 && /[、及与和]/u.test(cleaned)) {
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

function hasHardCodeConflict(a: ExtractedItemFeatures, b: ExtractedItemFeatures): boolean {
  const protoA = detectPrototypeStem(a.leadTitle);
  const protoB = detectPrototypeStem(b.leadTitle);
  if (Boolean(protoA) !== Boolean(protoB)) {
    const nonProto = protoA ? b.leadTitle : a.leadTitle;
    const stem = protoA ?? protoB!;
    if (nonProto.includes(stem) && nonProto.replace(stem, '').trim().length >= 2) {
      return true;
    }
  }

  const yearCodesA = a.explicitCodes.filter((c) => /^2[0-9][\u4e00-\u9fa5]/u.test(c));
  const yearCodesB = b.explicitCodes.filter((c) => /^2[0-9][\u4e00-\u9fa5]/u.test(c));
  if (yearCodesA.length > 0 && yearCodesB.length > 0) {
    const overlap = yearCodesA.some((c) => yearCodesB.includes(c));
    if (!overlap) return true;
  }

  if (a.guillemetTitles.length > 0 && b.guillemetTitles.length > 0) {
    const overlap = a.guillemetTitles.some((g) => b.guillemetTitles.includes(g));
    if (!overlap) return true;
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

function computePairSimilarity(
  a: ExtractedItemFeatures,
  b: ExtractedItemFeatures,
  idf: Map<string, number>,
): { score: number; reason: string; sharedCode?: string } {
  if (hasHardCodeConflict(a, b)) {
    return { score: 0, reason: '存在互斥课题号/标准书名号或原型边界' };
  }

  // Signal A: 显式括号代号 / 标准书名号 / 英文系统代号精确匹配
  const rawSharedCodes = a.explicitCodes.filter((c) => b.explicitCodes.includes(c));
  // 过滤宽泛组织代号（如 SWG26、ENG:swg26、NQI、ENG:nqi）必须配合词干重合方可合并
  const strictCodes = rawSharedCodes.filter(
    (c) => !/^(?:ENG:)?(?:swg26|nqi)$/i.test(c),
  );
  if (strictCodes.length > 0) {
    const code = strictCodes[0].replace(/^(?:STD|ENG):/, '');
    return { score: 0.96, reason: `共享显式项目/系统标识“${code}”`, sharedCode: code };
  }
  if (rawSharedCodes.length > 0) {
    const code = rawSharedCodes[0].replace(/^(?:STD|ENG):/, '').toUpperCase();
    const titleDice = diceSimilarity(a.titleGrams, b.titleGrams);
    if (titleDice >= 0.35) {
      return { score: 0.92, reason: `共享显式标识“${code}”且主题词干一致`, sharedCode: code };
    }
  }

  for (const g of a.guillemetTitles) {
    if (g.length >= 4 && b.item.cleanedText.includes(g)) {
      return { score: 0.93, reason: `共享标准/专题名称“${g}”`, sharedCode: g };
    }
  }
  for (const g of b.guillemetTitles) {
    if (g.length >= 4 && a.item.cleanedText.includes(g)) {
      return { score: 0.93, reason: `共享标准/专题名称“${g}”`, sharedCode: g };
    }
  }

  if (a.normalizedLead.length >= 3 && a.normalizedLead === b.normalizedLead) {
    return { score: 0.95, reason: `核心标题“${a.leadTitle}”完全一致` };
  }

  // Signal B: CJK 二元 Dice + 字符/词元 TF-IDF 余弦相似度
  const titleDice = diceSimilarity(a.titleGrams, b.titleGrams);
  const cosine = tfidfCosineSimilarity(a.allTokens, b.allTokens, idf);
  const combined = 0.55 * titleDice + 0.45 * cosine;

  return {
    score: Number(combined.toFixed(4)),
    reason: `跨月语义相似度匹配（Title Dice=${titleDice.toFixed(2)}, IDF Cosine=${cosine.toFixed(2)}）`,
  };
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

function chooseRepresentativeName(
  features: ExtractedItemFeatures[],
  familyRule?: DomainFamilyRule,
  priorBaseline?: PriorDocxBaseline | null,
): { canonicalName: string; shortCode?: string; aliases: string[] } {
  const aliasSet = new Set<string>();
  for (const f of features) {
    if (f.leadTitle.length >= 2) {
      aliasSet.add(f.leadTitle);
    }
    if (f.item.extractedTitleHint && f.item.extractedTitleHint.trim().length >= 2) {
      aliasSet.add(
        stripActionAndNoise(f.item.extractedTitleHint.trim()) ||
          f.item.extractedTitleHint.trim(),
      );
    }
  }

  if (familyRule) {
    return {
      canonicalName: familyRule.canonicalName,
      shortCode: familyRule.shortCode,
      aliases: Array.from(aliasSet),
    };
  }

  if (priorBaseline?.knownProjectAliases) {
    for (const known of priorBaseline.knownProjectAliases) {
      const code = known.canonicalCode.trim();
      if (
        code.length >= 2 &&
        features.some((f) => f.leadTitle.includes(code) || f.item.cleanedText.includes(code))
      ) {
        return {
          canonicalName: code,
          shortCode: code,
          aliases: Array.from(aliasSet),
        };
      }
    }
  }

  const sortedByMonthDesc = [...features].sort((a, b) => b.item.month - a.item.month);
  let chosen = sortedByMonthDesc[0]?.leadTitle ?? '未命名工作项';
  for (const f of sortedByMonthDesc) {
    if (f.leadTitle.length >= 3 && f.leadTitle.length <= 28) {
      chosen = f.leadTitle;
      break;
    }
  }

  let shortCode: string | undefined;
  for (const f of sortedByMonthDesc) {
    for (const c of f.explicitCodes) {
      if (!c.startsWith('STD:') && !c.startsWith('ENG:')) {
        shortCode = c;
        break;
      }
      if (c.startsWith('ENG:')) {
        const rawTok = f.leadTitle.match(/[A-Za-z][A-Za-z0-9_-]{2,24}/)?.[0];
        if (rawTok) {
          shortCode = rawTok;
          break;
        }
      }
    }
    if (shortCode) break;
  }

  return {
    canonicalName: chosen,
    shortCode,
    aliases: Array.from(aliasSet),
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
        .join(' ↔ ');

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
// 5. 主流程：确定性跨月实体消歧、下月计划桥接与原型裂变 DAG 构建
// ============================================================================

export function disambiguateProjects(
  bundle: IngestionBundle,
  priorBaseline?: PriorDocxBaseline | null,
): DisambiguationResult {
  const anomalies = collectDeduplicatedAnomalies(bundle);
  const truncatedAnomalySpanIds = new Set(
    anomalies
      .filter((a) => a.type === 'TRUNCATED_FRAGMENT' && a.spanId)
      .map((a) => a.spanId!),
  );

  const validActualItems: RawWorkItem[] = [];
  const validPlanItems: RawWorkItem[] = [];
  const discardedItems: RawWorkItem[] = [];
  const monthCategoryCounts = new Map<string, number>();

  const sortedReports = [...bundle.reports].sort((a, b) => a.month - b.month);
  for (const report of sortedReports) {
    for (const item of report.actualItems) {
      if (item.isTruncatedFragment || truncatedAnomalySpanIds.has(item.spanId)) {
        discardedItems.push(item);
      } else {
        validActualItems.push(item);
        const key = `${item.month}:${item.categoryId}`;
        monthCategoryCounts.set(key, (monthCategoryCounts.get(key) ?? 0) + 1);
      }
    }
    for (const pItem of report.planItems) {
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

  // Phase 1: 基于领域词干族（Domain Stem Family）与 Signal A / Signal B 的跨类别全局聚类
  const workingClusters: WorkingCluster[] = [];
  const familyClusterMap = new Map<string, WorkingCluster>();
  const SIMILARITY_MERGE_THRESHOLD = 0.42;

  for (const feat of actualFeatures) {
    const matchedRule = matchDomainFamily(feat, yearCtx.familyRules);
    if (matchedRule) {
      let existing = familyClusterMap.get(matchedRule.familyKey);
      if (!existing) {
        existing = {
          id: '',
          familyRule: matchedRule,
          canonicalName: matchedRule.canonicalName,
          shortCode: matchedRule.shortCode,
          actualFeatures: [feat],
          planBridgeSpans: [],
          unambiguousPlanSpans: new Set(),
          confidence: matchedRule.confidence,
          rationales: [`命中仪综所领域演进词干族「${matchedRule.canonicalName}」`],
          childProjectIds: [],
        };
        familyClusterMap.set(matchedRule.familyKey, existing);
        workingClusters.push(existing);
      } else {
        existing.actualFeatures.push(feat);
      }
      continue;
    }

    let bestCluster: WorkingCluster | undefined;
    let bestSim = 0;
    let bestReason = '';

    for (const candidate of workingClusters) {
      if (candidate.familyRule) continue;

      const coOccursSameMonthCat = candidate.actualFeatures.some(
        (af) =>
          af.item.month === feat.item.month && af.item.categoryId === feat.item.categoryId,
      );

      let clusterMaxSim = 0;
      let clusterReason = '';
      let conflict = false;

      for (const member of candidate.actualFeatures) {
        if (hasHardCodeConflict(member, feat)) {
          conflict = true;
          break;
        }
        const { score, reason, sharedCode } = computePairSimilarity(member, feat, idf);
        if (coOccursSameMonthCat && !sharedCode && score < 0.72) {
          continue;
        }
        if (score > clusterMaxSim) {
          clusterMaxSim = score;
          clusterReason = reason;
        }
      }

      if (!conflict && clusterMaxSim >= SIMILARITY_MERGE_THRESHOLD && clusterMaxSim > bestSim) {
        bestSim = clusterMaxSim;
        bestCluster = candidate;
        bestReason = clusterReason;
      }
    }

    if (bestCluster) {
      bestCluster.actualFeatures.push(feat);
      bestCluster.confidence = Math.min(
        bestCluster.confidence,
        Math.max(0.74, Math.min(bestSim, 0.96)),
      );
      if (!bestCluster.rationales.includes(bestReason)) {
        bestCluster.rationales.push(bestReason);
      }
    } else {
      workingClusters.push({
        id: '',
        canonicalName: feat.leadTitle,
        actualFeatures: [feat],
        planBridgeSpans: [],
        unambiguousPlanSpans: new Set(),
        confidence: 0.96,
        rationales: ['独立工作项目条目'],
        childProjectIds: [],
      });
    }
  }

  // Phase 2: Signal C — 下月工作计划跨月别名桥接（M月 R13:R20 -> M+1月 R3:R10）
  for (const pFeat of planFeatures) {
    const planMonth = pFeat.item.month;
    const compound = isCompoundMultiProjectPlan(pFeat.item.cleanedText);

    if (!compound) {
      const earlyMatches: Array<{ cluster: WorkingCluster; score: number }> = [];
      const nextMatches: Array<{ cluster: WorkingCluster; score: number }> = [];

      for (const wc of workingClusters) {
        const months = wc.actualFeatures.map((f) => f.item.month);
        const minM = Math.min(...months);
        const maxM = Math.max(...months);
        const affinity = clusterMaxAffinityToPlan(wc, pFeat, idf, yearCtx.familyRules);
        if (affinity < 0.36) continue;

        if (minM <= planMonth) {
          earlyMatches.push({ cluster: wc, score: affinity });
        }
        if (maxM >= planMonth + 1 && minM >= planMonth + 1 && minM <= planMonth + 2) {
          nextMatches.push({ cluster: wc, score: affinity });
        }
      }

      earlyMatches.sort((a, b) => b.score - a.score);
      nextMatches.sort((a, b) => b.score - a.score);

      if (earlyMatches.length === 1 && nextMatches.length === 1) {
        const earlyC = earlyMatches[0].cluster;
        const nextC = nextMatches[0].cluster;
        if (earlyC !== nextC) {
          const earlyMonths = new Set(earlyC.actualFeatures.map((f) => f.item.month));
          const hasMonthOverlap = nextC.actualFeatures.some((f) => earlyMonths.has(f.item.month));
          const hasConflict = earlyC.actualFeatures.some((ef) =>
            nextC.actualFeatures.some((nf) => hasHardCodeConflict(ef, nf)),
          );
          const bothLockedDifferentFamilies =
            earlyC.familyRule &&
            nextC.familyRule &&
            earlyC.familyRule.familyKey !== nextC.familyRule.familyKey;

          if (!hasMonthOverlap && !hasConflict && !bothLockedDifferentFamilies) {
            earlyC.actualFeatures.push(...nextC.actualFeatures);
            earlyC.planBridgeSpans.push(...nextC.planBridgeSpans, pFeat.item);
            earlyC.unambiguousPlanSpans.add(pFeat.item.spanId);
            if (!earlyC.familyRule && nextC.familyRule) {
              earlyC.familyRule = nextC.familyRule;
            }
            const bridgeConf = Number(
              Math.min(0.86, (earlyMatches[0].score + nextMatches[0].score) / 2).toFixed(2),
            );
            earlyC.confidence = earlyC.familyRule
              ? earlyC.familyRule.confidence
              : Math.max(0.76, bridgeConf);
            earlyC.rationales.push(
              `经 ${planMonth} 月下月工作计划“${pFeat.leadTitle}”跨月别名桥接归并`,
            );

            const idx = workingClusters.indexOf(nextC);
            if (idx >= 0) {
              workingClusters.splice(idx, 1);
            }
            continue;
          }
        }
      }
    }

    let topCluster: WorkingCluster | undefined;
    let topAffinity = 0;
    let secondAffinity = 0;

    for (const wc of workingClusters) {
      const affinity = clusterMaxAffinityToPlan(wc, pFeat, idf, yearCtx.familyRules);
      if (affinity > topAffinity) {
        secondAffinity = topAffinity;
        topAffinity = affinity;
        topCluster = wc;
      } else if (affinity > secondAffinity) {
        secondAffinity = affinity;
      }
    }

    if (topCluster && topAffinity >= 0.38) {
      if (!topCluster.planBridgeSpans.some((s) => s.spanId === pFeat.item.spanId)) {
        topCluster.planBridgeSpans.push(pFeat.item);
      }
      if (!compound && topAffinity - secondAffinity >= 0.15) {
        topCluster.unambiguousPlanSpans.add(pFeat.item.spanId);
      }
    }
  }

  // Phase 3: 确定性命名与 ID 分配
  workingClusters.sort((a, b) => {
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

  const usedIds = new Set<string>();
  for (let i = 0; i < workingClusters.length; i++) {
    const wc = workingClusters[i];
    const rep = chooseRepresentativeName(wc.actualFeatures, wc.familyRule, priorBaseline);
    wc.canonicalName = rep.canonicalName;
    wc.shortCode = rep.shortCode ?? wc.shortCode;

    const slugBase = (wc.shortCode ?? wc.canonicalName)
      .replace(/[^\u4e00-\u9fa5A-Za-z0-9]+/gu, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 20);
    const nonBroadShortCode =
      wc.shortCode && !/^(?:swg26|nqi)$/i.test(wc.shortCode) ? wc.shortCode : '';
    const primaryIdentity = (
      wc.familyRule?.familyKey ||
      nonBroadShortCode ||
      (wc.canonicalName && wc.canonicalName !== '未命名工作项' ? wc.canonicalName : '')
    )
      .trim()
      .replace(/\s+/g, ' ')
      .toLowerCase();
    const sortedActualForKey = sortSpansDeterministically(wc.actualFeatures.map((f) => f.item));
    const firstActual = sortedActualForKey[0];
    const fallbackIdentity = `${(firstActual?.cleanedText ?? '')
      .trim()
      .replace(/\s+/g, ' ')
      .toLowerCase()}:${firstActual?.categoryId ?? 8}`;
    const hash6 = fnv1aHash6(primaryIdentity || fallbackIdentity);

    const baseId = `proj_${slugBase || 'item'}_${hash6}`;
    let candidateId = baseId;
    let suffix = 2;
    while (usedIds.has(candidateId)) {
      candidateId = `${baseId}_${suffix++}`;
    }
    usedIds.add(candidateId);
    wc.id = candidateId;

    if (
      priorBaseline?.knownProjectAliases?.some(
        (k) =>
          wc.canonicalName.includes(k.canonicalCode) ||
          (wc.shortCode && k.canonicalCode.includes(wc.shortCode)),
      )
    ) {
      wc.rationales.push(`对齐 ${priorBaseline.year ?? '上年'} 年度考核表延续项目基线`);
    }
  }

  // Phase 4: 原型裂变（Prototype Fission 1-to-N DAG）推导
  for (const parent of workingClusters) {
    const parentMonths = parent.actualFeatures.map((f) => f.item.month);
    const parentMinMonth = Math.min(...parentMonths);
    const parentMaxMonth = Math.max(...parentMonths);

    const isDomainPrototype = Boolean(parent.familyRule?.isPrototypeParent);
    const genericProtoStem =
      detectPrototypeStem(parent.canonicalName) ??
      parent.actualFeatures.map((f) => detectPrototypeStem(f.leadTitle)).find(Boolean) ??
      null;

    if (!isDomainPrototype && !genericProtoStem) {
      continue;
    }

    const matchedChildren: WorkingCluster[] = [];
    for (const child of workingClusters) {
      if (child.id === parent.id || child.parentProjectId) continue;
      if (child.familyRule?.isPrototypeParent) continue;
      if (detectPrototypeStem(child.canonicalName)) continue;

      const childMinMonth = Math.min(...child.actualFeatures.map((f) => f.item.month));
      if (!(parentMinMonth < childMinMonth && parentMaxMonth <= childMinMonth)) {
        continue;
      }

      const domainGroupMatch =
        isDomainPrototype &&
        parent.familyRule?.fissionDomainGroup !== undefined &&
        parent.familyRule.fissionDomainGroup === child.familyRule?.fissionDomainGroup;

      const stemLineageMatch =
        genericProtoStem !== null &&
        (child.canonicalName.includes(genericProtoStem) ||
          child.actualFeatures.some((f) => f.leadTitle.includes(genericProtoStem)));

      if (domainGroupMatch || stemLineageMatch) {
        matchedChildren.push(child);
      }
    }

    if (matchedChildren.length >= 2) {
      for (const child of matchedChildren) {
        child.parentProjectId = parent.id;
        if (!parent.childProjectIds.includes(child.id)) {
          parent.childProjectIds.push(child.id);
        }
        child.rationales.push(
          `由早期原型「${parent.canonicalName}」（${parentMinMonth}–${parentMaxMonth}月）中期裂变演进`,
        );
      }
      parent.rationales.push(
        `中期裂变演化为 ${matchedChildren.length} 个专门化子系统：${matchedChildren
          .map((c) => c.canonicalName)
          .join('、')}`,
      );
    }
  }

  // Phase 5: 组装标准契约输出 DisambiguatedCluster[] 与全量 ArbitrationItem[]
  const clusters: DisambiguatedCluster[] = workingClusters.map((wc) => {
    const actualSpans = sortSpansDeterministically(wc.actualFeatures.map((f) => f.item));
    const planBridgeSpans = sortSpansDeterministically(wc.planBridgeSpans);
    const rep = chooseRepresentativeName(wc.actualFeatures, wc.familyRule, priorBaseline);
    const aliases = Array.from(
      new Set([
        ...rep.aliases,
        ...wc.planBridgeSpans
          .map((p) => stripActionAndNoise(extractLeadTitle(p)))
          .filter((t) => t.length >= 2),
      ]),
    );

    const { primaryCategoryId, observedCategories } = computeCategoriesForCluster(
      actualSpans,
      planBridgeSpans,
      wc.unambiguousPlanSpans,
      monthCategoryCounts,
    );

    const uniqueActualTitles = new Set(wc.actualFeatures.map((f) => f.normalizedLead));
    const finalConfidence =
      uniqueActualTitles.size <= 1
        ? Math.max(wc.confidence, 0.95)
        : Number(wc.confidence.toFixed(2));

    return {
      projectId: wc.id,
      canonicalName: wc.canonicalName,
      shortCode: wc.shortCode,
      aliases: aliases.length > 0 ? aliases : [wc.canonicalName],
      primaryCategoryId,
      observedCategories,
      parentProjectId: wc.parentProjectId,
      childProjectIds: [...wc.childProjectIds],
      confidence: finalConfidence,
      actualSpans,
      planBridgeSpans,
      mergeRationale: Array.from(new Set(wc.rationales)).join('；'),
    };
  });

  const { arbitrations: anomalyArbitrations, discardedSpanIds } = buildAnomalyArbitrations(
    bundle,
    anomalies,
    discardedItems,
  );
  const clusterArbitrations = buildClusterArbitrations(clusters);

  return {
    clusters,
    discardedSpanIds,
    arbitrations: [...anomalyArbitrations, ...clusterArbitrations],
  };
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
    discardedSpanIds: [...base.discardedSpanIds],
    arbitrations: [...preservedAnomalyArbs, ...refreshedClusterArbs],
  };
}
