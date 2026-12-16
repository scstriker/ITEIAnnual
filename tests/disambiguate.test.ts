import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import type {
  ITEICategoryId,
  IngestionAnomaly,
  IngestionBundle,
  MonthlyReportParsed,
  PriorDocxBaseline,
  RawWorkItem,
} from '../src/core/contract';
import {
  applyLlmDisambiguationPatch,
  disambiguateProjects,
  resolveClusterProjectId,
} from '../src/core/disambiguate';
import { ingestMonthlyFiles } from '../src/core/ingest';
import { runAnnualSynthesisPipeline } from '../src/core/pipeline';
import { parsePriorAnnualDocx } from '../src/core/priorDocxParser';

interface QuickItemSpec {
  month: number;
  section: 'actual' | 'plan';
  categoryId: ITEICategoryId;
  itemIndex: number;
  cleanedText: string;
  rawText?: string;
  extractedTitleHint?: string;
  itemizedDays?: number | null;
  categoryCellDays?: number;
  isTruncatedFragment?: boolean;
}

function makeSpanId(
  month: number,
  section: 'actual' | 'plan',
  categoryId: ITEICategoryId,
  itemIndex: number,
): string {
  const mm = String(month).padStart(2, '0');
  return `M${mm}#${section}.cat${categoryId}.i${itemIndex}`;
}

function cellRefFor(section: 'actual' | 'plan', categoryId: ITEICategoryId): string {
  const row = section === 'actual' ? 2 + categoryId : 12 + categoryId;
  return `B${row}`;
}

function makeItem(spec: QuickItemSpec): RawWorkItem {
  const spanId = makeSpanId(spec.month, spec.section, spec.categoryId, itemIndexOrZero(spec.itemIndex));
  const daysSuffix =
    spec.itemizedDays !== undefined && spec.itemizedDays !== null
      ? ` - ${spec.itemizedDays}`
      : '';
  return {
    spanId,
    month: spec.month,
    sheetName: '陈实',
    cellRef: cellRefFor(spec.section, spec.categoryId),
    section: spec.section,
    categoryId: spec.categoryId,
    itemIndex: spec.itemIndex,
    rawText: spec.rawText ?? `(${spec.itemIndex + 1}) ${spec.cleanedText}${daysSuffix}`,
    cleanedText: spec.cleanedText,
    extractedTitleHint: spec.extractedTitleHint,
    itemizedDays: spec.itemizedDays ?? null,
    categoryCellDays: spec.categoryCellDays ?? (spec.itemizedDays ?? 0),
    isTruncatedFragment: spec.isTruncatedFragment ?? false,
  };
}

function itemIndexOrZero(idx: number): number {
  return idx >= 0 ? idx : 0;
}

function emptyCatRecord<T>(val: T): Record<ITEICategoryId, T> {
  return { 1: val, 2: val, 3: val, 4: val, 5: val, 6: val, 7: val, 8: val };
}

function buildBundleFromSpecs(
  items: QuickItemSpec[],
  anomalies: IngestionAnomaly[] = [],
): IngestionBundle {
  const months = Array.from(
    new Set([...items.map((i) => i.month), ...anomalies.map((a) => a.month ?? 1)]),
  ).sort((a, b) => a - b);

  const reports: MonthlyReportParsed[] = months.map((month) => {
    const mItems = items.filter((i) => i.month === month).map(makeItem);
    const actualItems = mItems.filter((i) => i.section === 'actual');
    const planItems = mItems.filter((i) => i.section === 'plan');
    const categoryActualDays = emptyCatRecord(0);
    const categoryItemizedSumDays = emptyCatRecord<number | null>(null);

    for (const item of actualItems) {
      categoryActualDays[item.categoryId] = Math.max(
        categoryActualDays[item.categoryId],
        item.categoryCellDays,
      );
      if (item.itemizedDays !== null) {
        categoryItemizedSumDays[item.categoryId] =
          (categoryItemizedSumDays[item.categoryId] ?? 0) + item.itemizedDays;
      }
    }

    const mAnomalies = anomalies.filter((a) => a.month === month);
    for (const anom of mAnomalies) {
      if (anom.type === 'PHANTOM_HOURS' && anom.categoryId && anom.cellDays) {
        categoryActualDays[anom.categoryId] = anom.cellDays;
      }
    }

    const computedSum = Object.values(categoryActualDays).reduce((acc, v) => acc + v, 0);

    return {
      month,
      yearHint: 2026,
      filename: `monthly_${String(month).padStart(2, '0')}.xlsx`,
      employeeName: '陈实',
      periodText: `2026-${month}`,
      categoryActualDays,
      categoryItemizedSumDays,
      reportedTotalDays: computedSum,
      computedCategorySumDays: computedSum,
      hasFormulaOnTotal: true,
      actualItems,
      planItems,
      projectRows:
        month >= 8
          ? [{ month, tableType: 'longitudinal', name: '23球管可靠性' }]
          : [],
      ipRows: [],
      anomalies: mAnomalies,
    };
  });

  const coveredSet = new Set(months);
  const missingMonths = Array.from({ length: 12 }, (_, idx) => idx + 1).filter(
    (m) => !coveredSet.has(m),
  );

  return {
    year: 2026,
    employeeName: '陈实',
    coveredMonths: months,
    missingMonths,
    reports,
    allAnomalies: anomalies,
  };
}

function buildChenShi2026RealFixture(): {
  bundle: IngestionBundle;
  priorBaseline: PriorDocxBaseline;
} {
  const specs: QuickItemSpec[] = [
    // ================= MONTH 1 =================
    {
      month: 1,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '22超声',
      cleanedText: '22超声：参与绩效评价会，撰写PPT，补充测试平台和测试方法报告，准备审计材料',
      itemizedDays: 3,
      categoryCellDays: 15,
    },
    {
      month: 1,
      section: 'actual',
      categoryId: 1,
      itemIndex: 1,
      extractedTitleHint: '医养康一体化',
      cleanedText: '医养康一体化：参与绩效评价会，准备软件部署',
      itemizedDays: 2,
      categoryCellDays: 15,
    },
    {
      month: 1,
      section: 'actual',
      categoryId: 1,
      itemIndex: 2,
      extractedTitleHint: '行动计划-课题7-数字空间',
      cleanedText:
        '行动计划-课题7-数字空间：按照专家要求整改，编写任务一：术语词典的程序；撰写任务二：科技报告；撰写总结报告',
      itemizedDays: 10,
      categoryCellDays: 15,
    },
    {
      month: 1,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '开发提示词管理插件',
      itemizedDays: 5.5,
      categoryCellDays: 9.5,
    },
    {
      month: 1,
      section: 'actual',
      categoryId: 6,
      itemIndex: 1,
      cleanedText:
        '综述写作软件技术栈调研和实现，已完成以下模块（IEEE/WOS/CNKI查询、关键字检索式生成、大纲生成、Latex渲染），目前可以实现生成综述的架构',
      itemizedDays: 4,
      categoryCellDays: 9.5,
    },
    {
      month: 1,
      section: 'actual',
      categoryId: 7,
      itemIndex: 0,
      extractedTitleHint: '便携式一体化生命支持系统技术要求',
      cleanedText: '标准草案：修改中船海神《便携式一体化生命支持系统技术要求》标准草案',
      itemizedDays: 2,
      categoryCellDays: 2,
    },
    {
      month: 1,
      section: 'actual',
      categoryId: 8,
      itemIndex: 0,
      cleanedText: '准备年终总结',
      itemizedDays: 1,
      categoryCellDays: 2,
    },
    {
      month: 1,
      section: 'actual',
      categoryId: 8,
      itemIndex: 1,
      cleanedText: '合并部门年终总结',
      itemizedDays: 1,
      categoryCellDays: 2,
    },
    {
      month: 1,
      section: 'plan',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '综述写作软件的模块开发 ：图表模块、PDF读取模块、写作模块',
      categoryCellDays: 15,
    },

    // ================= MONTH 2 =================
    {
      month: 2,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '医养康一体化',
      cleanedText: '医养康一体化：撰写结题材料，准备审计材料',
      itemizedDays: 2,
      categoryCellDays: 5,
    },
    {
      month: 2,
      section: 'actual',
      categoryId: 1,
      itemIndex: 1,
      extractedTitleHint: '行动计划-课题7-数字空间',
      cleanedText: '行动计划-课题7-数字空间：撰写结题材料，包括结题报告、验收报告等',
      itemizedDays: 2,
      categoryCellDays: 5,
    },
    {
      month: 2,
      section: 'actual',
      categoryId: 1,
      itemIndex: 2,
      extractedTitleHint: '23球管可靠性',
      cleanedText: '23球管可靠性：和宋国正分割任务，参与绩效评价会议，撰写性能评价方案',
      itemizedDays: 1,
      categoryCellDays: 5,
    },
    {
      month: 2,
      section: 'actual',
      categoryId: 3,
      itemIndex: 0,
      cleanedText:
        '完成7个可靠性设计报告：分别是便携式一体化生命支持系统可靠性设计报告、MEMS流量传感器可靠性设计报告、5G远程超声机器人车系统可靠性设计报告等',
      itemizedDays: null,
      categoryCellDays: 10,
    },
    {
      month: 2,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: '等保测评',
      cleanedText: '等保测评：对 首台套平台 ，协助测评公司对网络设备、安全设备、硬件等进行测评工作',
      itemizedDays: null,
      categoryCellDays: 3,
    },
    {
      month: 2,
      section: 'plan',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '综述写作软件的模块开发 ：图表模块、PDF读取模块、写作模块',
      categoryCellDays: 15,
    },
    {
      month: 2,
      section: 'plan',
      categoryId: 6,
      itemIndex: 1,
      cleanedText: '等保测评完成',
      categoryCellDays: 15,
    },

    // ================= MONTH 3 =================
    {
      month: 3,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '22超声',
      cleanedText:
        '22超声：参加课题绩效讨论会，补充财务手续，修改课题四PPT，撰写整改报告并推进付款流程，补充专利摘要撰写及专利说明书',
      itemizedDays: 2,
      categoryCellDays: 8,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 1,
      itemIndex: 1,
      extractedTitleHint: '23球管可靠性',
      cleanedText:
        '23球管可靠性：与宋博同步研究进展，撰写性能评价方案及汇报PPT，编制下一步工作计划，准备方案论证会',
      itemizedDays: 2,
      categoryCellDays: 8,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 1,
      itemIndex: 2,
      extractedTitleHint: '医养康一体化',
      cleanedText: '医养康一体化：完成软件验收，提交预算调整申请并撰写调整理由',
      itemizedDays: 1,
      categoryCellDays: 8,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 1,
      itemIndex: 3,
      extractedTitleHint: '迈瑞重智院项目验收',
      cleanedText:
        '迈瑞重智院项目验收：协调软件开发公司到场，核实项目现状，梳理项目基本情况及本次费用情况',
      itemizedDays: 2,
      categoryCellDays: 8,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 1,
      itemIndex: 4,
      extractedTitleHint: '东软项目整改',
      cleanedText:
        '东软项目整改：赴沈阳整改材料，梳理独创性技术与报告、专利的对应关系，完成签字流程',
      itemizedDays: 1,
      categoryCellDays: 8,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 5,
      itemIndex: 0,
      cleanedText: '协助刘帅查询NQI项目生物制造NQI技术和超精密制造NQI技术国家奖信息',
      itemizedDays: 1.5,
      categoryCellDays: 1.5,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: '等保测评整改',
      cleanedText:
        '等保测评整改：完成首台套平台漏洞排查，明确部门与信息中心责任分工，协调整改并推进出具报告',
      itemizedDays: 2,
      categoryCellDays: 5.5,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 6,
      itemIndex: 1,
      extractedTitleHint: '亦庄基地平台资产盘点与效益化分析',
      cleanedText:
        '亦庄基地平台资产盘点与效益化分析：编写平台效益化报告，梳理首台套、大数据、云仿真三大平台现状',
      itemizedDays: 3,
      categoryCellDays: 5.5,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 7,
      itemIndex: 0,
      extractedTitleHint: '原子级制造术语合并标准草案软件开发',
      cleanedText:
        '原子级制造术语合并标准草案软件开发：分析术语合并软件的开发可行性，支撑陈凡红的标准草案编写工作',
      itemizedDays: 4,
      categoryCellDays: 4,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 8,
      itemIndex: 0,
      extractedTitleHint: '研究报告生成平台',
      cleanedText:
        '研究报告生成平台：完成本地版本开发，实现给定研究主题自动生成行业分析报告和科技报告功能，推进服务器及云端部署',
      itemizedDays: 1,
      categoryCellDays: 8.5,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 8,
      itemIndex: 1,
      extractedTitleHint: 'PDF综述生成软件',
      cleanedText: 'PDF综述生成软件：更新至第二版本，优化PDF读取与综述生成流程',
      itemizedDays: 2,
      categoryCellDays: 8.5,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 8,
      itemIndex: 2,
      extractedTitleHint: 'PPT生成工具',
      cleanedText: 'PPT生成工具：开发AIPPT生成功能',
      itemizedDays: 5,
      categoryCellDays: 8.5,
    },
    {
      month: 3,
      section: 'actual',
      categoryId: 8,
      itemIndex: 3,
      extractedTitleHint: '专利导航软件',
      cleanedText: '专利导航软件：分析专利的导航软件可行性',
      itemizedDays: 0.5,
      categoryCellDays: 8.5,
    },
    {
      month: 3,
      section: 'plan',
      categoryId: 1,
      itemIndex: 0,
      cleanedText: '23球管可靠性：召开方案论证会，根据专家意见修改评价方案，推进多医院平台数据采集',
    },
    {
      month: 3,
      section: 'plan',
      categoryId: 1,
      itemIndex: 1,
      cleanedText: '医养康一体化：完成尾款支付流程',
    },
    {
      month: 3,
      section: 'plan',
      categoryId: 3,
      itemIndex: 0,
      cleanedText: '跟进迈瑞重智院项目验收后续事项',
    },
    {
      month: 3,
      section: 'plan',
      categoryId: 3,
      itemIndex: 1,
      cleanedText: '推进万邦德项目收尾',
    },
    {
      month: 3,
      section: 'plan',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '等保测评：完成整改报告出具',
      categoryCellDays: 15,
    },
    {
      month: 3,
      section: 'plan',
      categoryId: 6,
      itemIndex: 1,
      cleanedText: '亦庄资产盘点收尾：完成软件部分盘点，汇总硬件清单，形成完整盘点报告',
      categoryCellDays: 15,
    },
    {
      month: 3,
      section: 'plan',
      categoryId: 6,
      itemIndex: 2,
      cleanedText: 'ITEIResearch平台完成云端部署上线',
      categoryCellDays: 15,
    },

    // ================= MONTH 4 =================
    {
      month: 4,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '23球管可靠性',
      cleanedText: '23球管可靠性：与宋博及课题二对接数据，完成项目执行情况填报',
      itemizedDays: null,
      categoryCellDays: 3,
    },
    {
      month: 4,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '继续开发部署录音、生图、综述、标准工作台等网页版，并部署至亦庄服务器',
      itemizedDays: null,
      categoryCellDays: 15,
    },
    {
      month: 4,
      section: 'actual',
      categoryId: 6,
      itemIndex: 1,
      cleanedText: '继续开发期刊抓取、PPT生成、按关键字生成行业研究综述报告等功能',
      itemizedDays: null,
      categoryCellDays: 15,
    },
    {
      month: 4,
      section: 'actual',
      categoryId: 6,
      itemIndex: 2,
      cleanedText: '结合部门能力，策划平台官网、三折页宣传册、服务能力展示等内容框架',
      itemizedDays: null,
      categoryCellDays: 15,
    },
    {
      month: 4,
      section: 'actual',
      categoryId: 6,
      itemIndex: 3,
      cleanedText: '推进大数据平台转一级和三级等保高危整改事项，跟进https证书等流程',
      itemizedDays: null,
      categoryCellDays: 15,
    },
    {
      month: 4,
      section: 'actual',
      categoryId: 7,
      itemIndex: 0,
      cleanedText: '协助刘翀翀完成7项标准答辩PPT，并将国标和团标的PPT架构和模板优化至软件中',
      itemizedDays: null,
      categoryCellDays: 6,
    },
    {
      month: 4,
      section: 'actual',
      categoryId: 7,
      itemIndex: 1,
      extractedTitleHint: '医疗装备组件管理要求',
      cleanedText: '协助李春霞等完成《医疗装备组件管理要求》答辩PPT初稿',
      itemizedDays: null,
      categoryCellDays: 6,
    },
    {
      month: 4,
      section: 'plan',
      categoryId: 1,
      itemIndex: 0,
      cleanedText: '继续推进23球管可靠性课题数据对接、评价方案完善和执行情况填报',
      categoryCellDays: 5,
    },
    {
      month: 4,
      section: 'plan',
      categoryId: 1,
      itemIndex: 1,
      cleanedText: '跟进主动健康项目论文、审计、测试等费用支付闭环',
      categoryCellDays: 5,
    },
    {
      month: 4,
      section: 'plan',
      categoryId: 4,
      itemIndex: 0,
      cleanedText: '完成部门官网思维导图、拓扑图和网页原型',
      categoryCellDays: 3,
    },

    // ================= MONTH 5 =================
    {
      month: 5,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '23球管可靠性',
      cleanedText:
        '23球管可靠性：开展方案评审专家论证会，球管数据数据分析、撰写性能一致性评价方案，和宋国正合并汇报ppt',
      itemizedDays: 3,
      categoryCellDays: 3,
    },
    {
      month: 5,
      section: 'actual',
      categoryId: 3,
      itemIndex: 0,
      extractedTitleHint: '完成中元汇吉横向合同',
      cleanedText: '完成中元汇吉横向合同：完成血球分析仪可靠性设计咨询报告',
      itemizedDays: 5,
      categoryCellDays: 5,
    },
    {
      month: 5,
      section: 'actual',
      categoryId: 5,
      itemIndex: 0,
      cleanedText:
        '协助李春霞、任城宇完成医疗装备组件管理要求的报告，调研了放疗设备、手术机器人、光子计数CT、常规CT和呼吸机五类高端医疗装备，覆盖22个国内外代表性产品',
      itemizedDays: 2,
      categoryCellDays: 2,
    },
    {
      month: 5,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: '部门网站设计',
      cleanedText: '部门网站设计：结合部门所有情况，设计树状的网站内容思维导图',
      itemizedDays: 7,
      categoryCellDays: 12,
    },
    {
      month: 5,
      section: 'actual',
      categoryId: 6,
      itemIndex: 1,
      extractedTitleHint: '医疗装备数据调研',
      cleanedText:
        '医疗装备数据调研：确定数据指标227项，确定每项指标的来源、清洗、使用和归档方法，涉及工具、流程、开发计划、技术路线选择等方案的确定',
      itemizedDays: 5,
      categoryCellDays: 12,
    },
    {
      month: 5,
      section: 'actual',
      categoryId: 7,
      itemIndex: 0,
      extractedTitleHint: '标准管理进度',
      cleanedText: '标准管理进度：协助石竹玉按照要求完成管理进度功能',
      itemizedDays: 1,
      categoryCellDays: 3,
    },
    {
      month: 5,
      section: 'actual',
      categoryId: 7,
      itemIndex: 1,
      extractedTitleHint: '标准答辩PPT',
      cleanedText: '标准答辩PPT：解析国家标准和行业标准的PPT模板',
      itemizedDays: 2,
      categoryCellDays: 3,
    },

    // ================= MONTH 6 =================
    {
      month: 6,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '23球管可靠性',
      cleanedText:
        '23球管可靠性：完成华西专家联络及专家咨询会组织，整理会议资料、专家意见和电子签名，推进性能一致性评价方案及汇报PPT编制',
      itemizedDays: 3,
      categoryCellDays: 3,
    },
    {
      month: 6,
      section: 'actual',
      categoryId: 3,
      itemIndex: 0,
      extractedTitleHint: '中元汇吉项目',
      cleanedText: '中元汇吉项目：依据合同要求完成可靠性设计咨询报告初稿，补充图表、并完善修改内容',
      itemizedDays: 3,
      categoryCellDays: 3,
    },
    {
      month: 6,
      section: 'actual',
      categoryId: 5,
      itemIndex: 0,
      extractedTitleHint: '医疗装备行业数据调研',
      cleanedText:
        '医疗装备行业数据调研：围绕进出口及注册证数据，梳理指标、来源、清洗、使用、可视化和归档流程，推进证据卡及数据原型设计',
      itemizedDays: 3,
      categoryCellDays: 4,
    },
    {
      month: 6,
      section: 'actual',
      categoryId: 5,
      itemIndex: 1,
      extractedTitleHint: '信息安全评价（配合刘帅）',
      cleanedText: '信息安全评价（配合刘帅）：梳理评价范围、基础材料和指标框架，形成阶段性方案',
      itemizedDays: 1,
      categoryCellDays: 4,
    },
    {
      month: 6,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '推进部门网页思维导图',
      itemizedDays: 3,
      categoryCellDays: 7,
    },
    {
      month: 6,
      section: 'actual',
      categoryId: 6,
      itemIndex: 1,
      cleanedText: '完成高质量专项管理系统原型(配合孙振）',
      itemizedDays: 2,
      categoryCellDays: 7,
    },
    {
      month: 6,
      section: 'actual',
      categoryId: 7,
      itemIndex: 0,
      cleanedText: '持续迭代SWG26标准进度甘特图管理（配合石竹玉）',
      itemizedDays: 5,
      categoryCellDays: 6,
    },
    {
      month: 6,
      section: 'actual',
      categoryId: 7,
      itemIndex: 1,
      cleanedText: '完成团体标准答辩PPT模板解析复用（配合刘翀翀）',
      itemizedDays: 1,
      categoryCellDays: 6,
    },
    {
      month: 6,
      section: 'actual',
      categoryId: 8,
      itemIndex: 0,
      cleanedText: '梳理草案合并、图片绘制、PPT生成三项工具的软著申报材料',
      itemizedDays: 2,
      categoryCellDays: 2,
    },
    {
      month: 6,
      section: 'plan',
      categoryId: 5,
      itemIndex: 0,
      cleanedText: '完善医疗装备进出口和注册证数据原型，细化证据卡、指标口径及归档机制',
    },
    {
      month: 6,
      section: 'plan',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '完善专项管理系统原型及高质量专项管理流程',
    },
    {
      month: 6,
      section: 'plan',
      categoryId: 6,
      itemIndex: 1,
      cleanedText: '推进技术就绪度和自主化评价材料整理及ITEI Canvas功能融合',
    },

    // ================= MONTH 7 =================
    {
      month: 7,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '23球管可靠性',
      cleanedText:
        '23球管可靠性：完成6月任务、项目进展及经费支出材料整理，编制7月阶段汇报PPT；形成性能一致性评价报告初稿',
      itemizedDays: 2,
      categoryCellDays: 2,
    },
    {
      month: 7,
      section: 'actual',
      categoryId: 5,
      itemIndex: 0,
      rawText: '(1) 原子级',
      cleanedText: '原子级',
      itemizedDays: null,
      categoryCellDays: 0,
      isTruncatedFragment: true,
    },
    {
      month: 7,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '继续完善专项管理系统原型及项目管理流程（配合孙振）',
      itemizedDays: 2,
      categoryCellDays: 5,
    },
    {
      month: 7,
      section: 'actual',
      categoryId: 6,
      itemIndex: 1,
      cleanedText: '开展原子级制造数据库需求梳理及原型设计（配合廉睿超）',
      itemizedDays: 3,
      categoryCellDays: 5,
    },
    {
      month: 7,
      section: 'actual',
      categoryId: 6,
      itemIndex: 2,
      extractedTitleHint: '医疗装备行业数据调研',
      cleanedText:
        '医疗装备行业数据调研：推进医疗器械HS编码及进出口数据工作，基于中国海关、UN Comtrade梳理编码和数据来源',
      itemizedDays: 5,
      categoryCellDays: 5,
    },
    {
      month: 7,
      section: 'actual',
      categoryId: 6,
      itemIndex: 3,
      extractedTitleHint: '医疗装备注册数据调研',
      cleanedText:
        '医疗装备注册数据调研：梳理医疗器械注册证数据来源、字段和获取路径，启动注册数据采集及结构设计',
      itemizedDays: 2,
      categoryCellDays: 5,
    },
    {
      month: 7,
      section: 'plan',
      categoryId: 5,
      itemIndex: 0,
      cleanedText:
        '继续完善医疗器械HS编码清单，补充逐码来源与事实核查，推进进出口和注册证数据抓取、清洗及联动分析',
    },
    {
      month: 7,
      section: 'plan',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '持续完善专项管理系统，推进原子级制造数据库需求实现',
    },

    // ================= MONTH 8 =================
    {
      month: 8,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '23球管可靠性',
      cleanedText:
        '23球管可靠性：围绕8项性能指标梳理标称值与时变值属性，推进性能一致性评价报告编制',
      itemizedDays: 5,
      categoryCellDays: 5,
    },
    {
      month: 8,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: '完善传感器专项管理系统',
      cleanedText:
        '完善传感器专项管理系统：基于医疗装备专项管理系统调整，保留早期阶段管理功能，并推进与实际业务流程的适配',
      itemizedDays: 2,
      categoryCellDays: 13,
    },
    {
      month: 8,
      section: 'actual',
      categoryId: 6,
      itemIndex: 1,
      extractedTitleHint: '完善传感器专家库系统',
      cleanedText: '完善传感器专家库系统：新增专家库面板，结合专项管理业务推进专家信息管理功能',
      itemizedDays: 2,
      categoryCellDays: 13,
    },
    {
      month: 8,
      section: 'actual',
      categoryId: 6,
      itemIndex: 2,
      extractedTitleHint: '推进医疗装备专项管理系统',
      cleanedText:
        '推进医疗装备专项管理系统：围绕两张表管理内容进行统一，与孙振讨论系统功能及管理逻辑',
      itemizedDays: 2,
      categoryCellDays: 13,
    },
    {
      month: 8,
      section: 'actual',
      categoryId: 6,
      itemIndex: 3,
      extractedTitleHint: '医疗装备行业数据调研',
      cleanedText:
        '医疗装备行业数据调研：推进医疗器械HS编码检索与核查，完善进出口数据来源、编码及数据整理工作；持续推进注册证数据调研',
      itemizedDays: 5,
      categoryCellDays: 13,
    },
    {
      month: 8,
      section: 'actual',
      categoryId: 6,
      itemIndex: 4,
      extractedTitleHint: '传感器指南合并工具',
      cleanedText:
        '传感器指南合并工具：开发指南基本信息展示功能，完成PDF指南OCR提取、信息展示及本地运行方案梳理',
      itemizedDays: 2,
      categoryCellDays: 13,
    },
    {
      month: 8,
      section: 'plan',
      categoryId: 5,
      itemIndex: 0,
      cleanedText:
        '持续推进医疗器械HS编码及进出口数据整理，完善数据核查、来源分类及数据库建设；推进注册证数据抓取、清洗和结构化整理',
    },
    {
      month: 8,
      section: 'plan',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '持续完善传感器专项管理系统、专家库及医疗装备专项管理系统，推进功能整合与实际业务适配',
    },
    {
      month: 8,
      section: 'plan',
      categoryId: 6,
      itemIndex: 1,
      cleanedText: '持续推进传感器指南信息展示系统开发',
    },

    // ================= MONTH 9 =================
    {
      month: 9,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '23球管可靠性',
      cleanedText:
        '23球管可靠性：修订性能一致性/可靠性分析报告第5章，配合华西医院项目会议及专家论证准备',
      itemizedDays: 4,
      categoryCellDays: 5,
    },
    {
      month: 9,
      section: 'actual',
      categoryId: 1,
      itemIndex: 1,
      extractedTitleHint: '专项验收与数据汇交',
      cleanedText:
        '专项验收与数据汇交：整理数字空间—物理空间复核及相关验收材料；补充专家意见及专家名单等支撑材料',
      itemizedDays: 1,
      categoryCellDays: 5,
    },
    {
      month: 9,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: '医疗器械产业数据系统',
      cleanedText:
        '医疗器械产业数据系统：集中推进HS编码与进出口数据模块，形成系统实施规格书',
      itemizedDays: 7,
      categoryCellDays: 15,
    },
    {
      month: 9,
      section: 'actual',
      categoryId: 6,
      itemIndex: 1,
      extractedTitleHint: '技术就绪度和制造成熟度软件',
      cleanedText: '技术就绪度和制造成熟度软件：开展TRL/MRL软件开发，梳理评价规则与自动核验流程',
      itemizedDays: 5,
      categoryCellDays: 15,
    },
    {
      month: 9,
      section: 'actual',
      categoryId: 6,
      itemIndex: 2,
      extractedTitleHint: '原子级制造产业链图谱软件',
      cleanedText:
        '原子级制造产业链图谱软件：基于现有资料完善产业链图谱功能方案，推进按地域、产业链阶段展示及数据导出',
      itemizedDays: 2,
      categoryCellDays: 15,
    },
    {
      month: 9,
      section: 'actual',
      categoryId: 6,
      itemIndex: 3,
      extractedTitleHint: '医疗装备专项管理系统',
      cleanedText:
        '医疗装备专项管理系统：根据已确定方案继续梳理管理逻辑和系统功能，完成开发前讨论与需求收敛',
      itemizedDays: 1,
      categoryCellDays: 15,
    },
    {
      month: 9,
      section: 'plan',
      categoryId: 1,
      itemIndex: 0,
      cleanedText: '跟进专项验收后续事项，完成查新、专家意见、数据汇交及补充材料的最终整理',
    },
    {
      month: 9,
      section: 'plan',
      categoryId: 6,
      itemIndex: 0,
      cleanedText: '继续完善医疗器械产业数据系统，补齐整机、关键零部件及上游分类的HS编码',
    },
    {
      month: 9,
      section: 'plan',
      categoryId: 6,
      itemIndex: 1,
      cleanedText: '继续开发TRL/MRL评价软件，在初版Demo基础上细化评价检查点、证明材料自动核验方案',
    },

    // ================= MONTH 10 =================
    {
      month: 10,
      section: 'actual',
      categoryId: 1,
      itemIndex: 0,
      extractedTitleHint: '23球管可靠性',
      cleanedText:
        '23球管可靠性：完成专家函审/论证材料准备；根据专家意见修改研究报告、绩效报告和分析章节，并补充YY/T 0310-2025等评价依据',
      itemizedDays: 5,
      categoryCellDays: 5,
    },
    {
      month: 10,
      section: 'actual',
      categoryId: 6,
      itemIndex: 0,
      extractedTitleHint: 'TRL/MRL评价系统',
      cleanedText:
        'TRL/MRL评价系统：完成Demo第二轮、第三轮修改，围绕评价流程继续完善系统功能；新增专家评审、专家库等模块',
      itemizedDays: 4,
      categoryCellDays: 24,
    },
    {
      month: 10,
      section: 'actual',
      categoryId: 6,
      itemIndex: 1,
      extractedTitleHint: 'TRL评价细则证据核验自动化',
      cleanedText:
        'TRL评价细则证据核验自动化：将77项TRL评价细则独立开展自动化核验能力分析，拆解形成172个事实检查点',
      itemizedDays: 3,
      categoryCellDays: 24,
    },
    {
      month: 10,
      section: 'actual',
      categoryId: 6,
      itemIndex: 2,
      extractedTitleHint: '医疗器械产业数据系统/MDES',
      cleanedText:
        '医疗器械产业数据系统/MDES：持续推进系统方案、实施规格和数据采集开发，形成面向八类指标簇的实施规格',
      itemizedDays: 9,
      categoryCellDays: 24,
    },
    {
      month: 10,
      section: 'actual',
      categoryId: 6,
      itemIndex: 3,
      extractedTitleHint: '重点专项指南库/传感器专项指南管理软件',
      cleanedText:
        '重点专项指南库/传感器专项指南管理软件：完成1.0.0版本整理和交付，将“智能传感器”重点专项2021—2024年度4份申报指南、118条任务整理为三级结构',
      itemizedDays: 6,
      categoryCellDays: 24,
    },
    {
      month: 10,
      section: 'actual',
      categoryId: 6,
      itemIndex: 4,
      extractedTitleHint: '平台安全与运维',
      cleanedText:
        '平台安全与运维：完成SSL证书申请；处置影像平台漏洞并形成整改意见，协调软件公司修复',
      itemizedDays: 2,
      categoryCellDays: 24,
    },
    {
      month: 10,
      section: 'actual',
      categoryId: 7,
      itemIndex: 0,
      cleanedText: '完成SWG26白皮书初稿及后续修改',
      itemizedDays: 2,
      categoryCellDays: 1,
    },
  ];

  const anomalies: IngestionAnomaly[] = [
    {
      id: 'anom-m06-cat6-hours',
      type: 'HOURS_MISMATCH',
      severity: 'warning',
      month: 6,
      categoryId: 6,
      cellRef: 'B8',
      message: '6月（6）实验室和平台运维 B8分项之和 5 天 ≠ C8小计 7 天',
      cellDays: 7,
      itemizedSumDays: 5,
      recommendedDays: 7,
    },
    {
      id: 'anom-m07-cat5-frag',
      type: 'TRUNCATED_FRAGMENT',
      severity: 'warning',
      month: 7,
      categoryId: 5,
      cellRef: 'B7',
      spanId: 'M07#actual.cat5.i0',
      message: '7月 B7 检测到残缺半截废片 "(1) 原子级"',
    },
    {
      id: 'anom-m07-cat6-hours',
      type: 'HOURS_MISMATCH',
      severity: 'error',
      month: 7,
      categoryId: 6,
      cellRef: 'B8',
      message: '7月（6）实验室和平台运维 B8分项之和 12 天 ≠ C8小计 5 天',
      cellDays: 5,
      itemizedSumDays: 12,
      recommendedDays: 12,
    },
    {
      id: 'anom-m09-cat8-phantom',
      type: 'PHANTOM_HOURS',
      severity: 'warning',
      month: 9,
      categoryId: 8,
      cellRef: 'B10',
      message: '9月（8）其他 B10无具体工作内容文本，但C10填报 2 天',
      cellDays: 2,
      itemizedSumDays: 0,
      recommendedDays: 2,
    },
    {
      id: 'anom-m10-cat7-hours',
      type: 'HOURS_MISMATCH',
      severity: 'warning',
      month: 10,
      categoryId: 7,
      cellRef: 'B9',
      message: '10月（7）标准化工作 B9分项之和 2 天 ≠ C9小计 1 天',
      cellDays: 1,
      itemizedSumDays: 2,
      recommendedDays: 2,
    },
  ];

  const priorBaseline: PriorDocxBaseline = {
    year: 2025,
    employeeName: '陈实',
    department: '传感与仪器中心',
    jobTitle: '工程师',
    annualGoalsOverview: '围绕传感与仪器中心年度主责方向开展工作',
    categoryGoals: {
      1: '完成3项课题任务的年度研究工作',
    },
    knownProjectAliases: [
      { canonicalCode: '22超声', categoryId: 1, snippet: '【22超声】申请专利1项，配合牵头单位项目验收。' },
      { canonicalCode: '医养康一体化', categoryId: 1, snippet: '【医养康一体化】，完成论文1篇。' },
      { canonicalCode: '23球管可靠性', categoryId: 1, snippet: '【23球管可靠性】，完成中期验收。' },
      {
        canonicalCode: '光子CT（PCCT）专题报告',
        categoryId: 3,
        snippet: '[光子CT（PCCT）专题报告]：完成多轮修改，按期交付。',
      },
    ],
    embeddedMediaCount: 5,
  };

  return {
    bundle: buildBundleFromSpecs(specs, anomalies),
    priorBaseline,
  };
}

describe('AC-004: Entity Disambiguation, Plan-Bridging & Prototype Fission DAG', () => {
  it('clusters MDES across M05-M10 and across Cat 5 & Cat 6 with canonical name 医疗器械产业数据系统（MDES）', () => {
    const { bundle, priorBaseline } = buildChenShi2026RealFixture();
    const res = disambiguateProjects(bundle, priorBaseline);

    const mdes = res.clusters.find((c) => c.canonicalName === '医疗器械产业数据系统（MDES）');
    expect(mdes).toBeDefined();
    expect(mdes!.shortCode).toBe('MDES');
    expect(mdes!.primaryCategoryId).toBe(6);
    expect(mdes!.observedCategories).toEqual([5, 6]);

    const actualMonths = Array.from(new Set(mdes!.actualSpans.map((s) => s.month))).sort(
      (a, b) => a - b,
    );
    expect(actualMonths).toEqual([5, 6, 7, 8, 9, 10]);
    expect(mdes!.actualSpans).toHaveLength(7);
    expect(mdes!.actualSpans.every((s) => s.section === 'actual')).toBe(true);
    expect(mdes!.planBridgeSpans.length).toBeGreaterThanOrEqual(4);
    expect(mdes!.planBridgeSpans.every((s) => s.section === 'plan')).toBe(true);

    const allMdesText = mdes!.actualSpans.map((s) => s.cleanedText).join('\n');
    expect(allMdesText).not.toContain('医疗装备专项管理系统');
    expect(allMdesText).not.toContain('组件管理要求');

    const drift = res.arbitrations.find(
      (a) => a.kind === 'CATEGORY_DRIFT' && a.projectId === mdes!.projectId,
    );
    expect(drift).toBeDefined();
    expect(drift!.options.map((o) => Number(o.payload.categoryId)).sort()).toEqual([5, 6]);
    const recOpt = drift!.options.find((o) => o.optionId === drift!.recommendedOptionId);
    expect(recOpt?.payload.categoryId).toBe(6);
  });

  it('bridges 综述写作软件 / 研究报告生成平台 / PDF综述生成软件 / ITEIResearch / 按关键字生成行业研究综述报告 into AI综述与研究报告生成平台（ITEIResearch）', () => {
    const { bundle, priorBaseline } = buildChenShi2026RealFixture();
    const res = disambiguateProjects(bundle, priorBaseline);

    const iteiResearch = res.clusters.find(
      (c) => c.canonicalName === 'AI综述与研究报告生成平台（ITEIResearch）',
    );
    expect(iteiResearch).toBeDefined();
    expect(iteiResearch!.shortCode).toBe('ITEIResearch');
    expect(iteiResearch!.primaryCategoryId).toBe(6);
    expect(iteiResearch!.observedCategories).toEqual([6, 8]);

    const actualMonths = Array.from(new Set(iteiResearch!.actualSpans.map((s) => s.month))).sort(
      (a, b) => a - b,
    );
    expect(actualMonths).toEqual([1, 3, 4]);
    expect(iteiResearch!.actualSpans.every((s) => s.section === 'actual')).toBe(true);

    const m03PlanAttached = iteiResearch!.planBridgeSpans.some((s) =>
      s.cleanedText.includes('ITEIResearch'),
    );
    expect(m03PlanAttached).toBe(true);

    const drift = res.arbitrations.find(
      (a) => a.kind === 'CATEGORY_DRIFT' && a.projectId === iteiResearch!.projectId,
    );
    expect(drift).toBeDefined();
  });

  it('models 1-to-4 Prototype Fission DAG from 专项管理系统原型 (M06-M07) to 4 specialized systems (M08-M10) without duplicating spans', () => {
    const { bundle, priorBaseline } = buildChenShi2026RealFixture();
    const res = disambiguateProjects(bundle, priorBaseline);

    const prototypeParent = res.clusters.find(
      (c) =>
        c.canonicalName.includes('专项管理系统原型') &&
        c.childProjectIds.length >= 4,
    );
    expect(prototypeParent).toBeDefined();

    const parentMonths = prototypeParent!.actualSpans.map((s) => s.month).sort((a, b) => a - b);
    expect(parentMonths).toEqual([6, 7]);

    const sensorMgmt = res.clusters.find((c) => c.canonicalName.includes('传感器专项管理系统'));
    const expertDb = res.clusters.find((c) => c.canonicalName.includes('传感器专家库系统'));
    const medEquipMgmt = res.clusters.find((c) => c.canonicalName.includes('医疗装备专项管理系统'));
    const guideSoftware = res.clusters.find(
      (c) =>
        c.canonicalName.includes('重点专项指南库') ||
        c.canonicalName.includes('传感器专项指南管理软件'),
    );

    expect(sensorMgmt).toBeDefined();
    expect(expertDb).toBeDefined();
    expect(medEquipMgmt).toBeDefined();
    expect(guideSoftware).toBeDefined();

    for (const child of [sensorMgmt!, expertDb!, medEquipMgmt!, guideSoftware!]) {
      expect(child.parentProjectId).toBe(prototypeParent!.projectId);
      expect(prototypeParent!.childProjectIds).toContain(child.projectId);
      expect(child.actualSpans.every((s) => s.month >= 8)).toBe(true);
    }

    expect(guideSoftware!.actualSpans.map((s) => s.month).sort((a, b) => a - b)).toEqual([8, 10]);
    expect(
      guideSoftware!.planBridgeSpans.some((s) => s.cleanedText.includes('传感器指南信息展示系统')),
    ).toBe(true);

    const allClusterActualIds = res.clusters.flatMap((c) => c.actualSpans.map((s) => s.spanId));
    expect(new Set(allClusterActualIds).size).toBe(allClusterActualIds.length);
  });

  it('resolves 医养康一体化<->主动健康, 数字空间<->专项验收与数据汇交, 技术就绪度<->TRL/MRL评价系统, SWG26 code precision, and 迈瑞重智院 Cat 1 vs Cat 3 drift', () => {
    const { bundle, priorBaseline } = buildChenShi2026RealFixture();
    const res = disambiguateProjects(bundle, priorBaseline);

    const yiyangkang = res.clusters.find((c) => c.canonicalName.includes('医养康一体化'));
    expect(yiyangkang).toBeDefined();
    expect(yiyangkang!.actualSpans.map((s) => s.month).sort((a, b) => a - b)).toEqual([1, 2, 3]);
    expect(yiyangkang!.planBridgeSpans.some((s) => s.cleanedText.includes('主动健康'))).toBe(true);

    const digitalSpace = res.clusters.find((c) => c.canonicalName.includes('数字空间'));
    expect(digitalSpace).toBeDefined();
    expect(digitalSpace!.actualSpans.map((s) => s.month).sort((a, b) => a - b)).toEqual([1, 2, 9]);

    const trl = res.clusters.find((c) => c.canonicalName === 'TRL/MRL评价系统');
    expect(trl).toBeDefined();
    expect(trl!.actualSpans).toHaveLength(3);
    expect(trl!.planBridgeSpans.some((s) => s.cleanedText.includes('技术就绪度'))).toBe(true);

    const mindray = res.clusters.find((c) => c.canonicalName.includes('迈瑞重智院'));
    expect(mindray).toBeDefined();
    expect(mindray!.observedCategories).toEqual([1, 3]);
    const mindrayDrift = res.arbitrations.find(
      (a) => a.kind === 'CATEGORY_DRIFT' && a.projectId === mindray!.projectId,
    );
    expect(mindrayDrift).toBeDefined();

    // SWG26白皮书 must NOT falsely extract "26白皮书..." as a year-prefixed longitudinal code
    const swgWhitepaper = res.clusters.find((c) => c.canonicalName.includes('SWG26白皮书'));
    expect(swgWhitepaper).toBeDefined();
    expect(swgWhitepaper!.shortCode).toBe('SWG26');

    const c22 = res.clusters.find((c) => c.shortCode === '22超声');
    const c23 = res.clusters.find((c) => c.shortCode === '23球管可靠性');
    expect(c22).toBeDefined();
    expect(c23).toBeDefined();
    expect(c22!.projectId).not.toBe(c23!.projectId);
    expect(c23!.actualSpans).toHaveLength(9);
  });

  it('filters truncated fragments into discardedSpanIds and emits FRAGMENT_DISCARD, HOURS_CONFLICT, and PHANTOM_HOURS_CONFIRM arbitrations', () => {
    const { bundle, priorBaseline } = buildChenShi2026RealFixture();
    const res = disambiguateProjects(bundle, priorBaseline);

    expect(res.discardedSpanIds).toEqual(['M07#actual.cat5.i0']);
    const allActualIds = res.clusters.flatMap((c) => c.actualSpans.map((s) => s.spanId));
    expect(allActualIds).not.toContain('M07#actual.cat5.i0');

    const fragArbs = res.arbitrations.filter((a) => a.kind === 'FRAGMENT_DISCARD');
    expect(fragArbs).toHaveLength(1);
    expect(fragArbs[0].options.map((o) => o.optionId)).toEqual(['discard', 'keep']);
    expect(fragArbs[0].recommendedOptionId).toBe('discard');
    expect(fragArbs[0].selectedOptionId).toBe('discard');

    const hoursArbs = res.arbitrations
      .filter((a) => a.kind === 'HOURS_CONFLICT')
      .sort((a, b) => (a.month ?? 0) - (b.month ?? 0));
    expect(hoursArbs).toHaveLength(3);

    expect(hoursArbs[0].month).toBe(6);
    expect(hoursArbs[0].options.map((o) => o.optionId)).toEqual(['itemized', 'cell']);
    expect(hoursArbs[0].recommendedOptionId).toBe('cell');

    expect(hoursArbs[1].month).toBe(7);
    expect(hoursArbs[1].recommendedOptionId).toBe('itemized');

    expect(hoursArbs[2].month).toBe(10);
    expect(hoursArbs[2].recommendedOptionId).toBe('itemized');

    const phantomArbs = res.arbitrations.filter((a) => a.kind === 'PHANTOM_HOURS_CONFIRM');
    expect(phantomArbs).toHaveLength(1);
    expect(phantomArbs[0].month).toBe(9);
    expect(phantomArbs[0].categoryId).toBe(8);
    expect(phantomArbs[0].options.map((o) => o.optionId)).toEqual([
      'keep_in_category',
      'zero_out',
    ]);
    expect(phantomArbs[0].recommendedOptionId).toBe('keep_in_category');
    expect(phantomArbs[0].selectedOptionId).toBe('keep_in_category');
  });

  it('algorithmically bridges novel unseen project aliases via Next-Month-Plan Bridge (Signal C) and emits ENTITY_MERGE when confidence < 0.90', () => {
    const bundle = buildBundleFromSpecs([
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: '工业网关采集程序',
        cleanedText: '工业网关采集程序：完成Modbus协议解析与边缘缓存模块开发',
        itemizedDays: 4,
      },
      {
        month: 2,
        section: 'plan',
        categoryId: 6,
        itemIndex: 0,
        cleanedText: '工业网关采集程序（EdgeLink网关系统）：完成现场联调与云端数据接入',
      },
      {
        month: 3,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: 'EdgeLink网关系统',
        cleanedText: 'EdgeLink网关系统：完成现场联调、断网续传测试与云端数据接入',
        itemizedDays: 5,
      },
    ]);

    const res = disambiguateProjects(bundle, null);
    expect(res.clusters).toHaveLength(1);
    const cluster = res.clusters[0];
    expect(cluster.actualSpans).toHaveLength(2);
    expect(cluster.planBridgeSpans).toHaveLength(1);
    expect(cluster.planBridgeSpans[0].section).toBe('plan');
    expect(cluster.confidence).toBeLessThan(0.9);

    const mergeArb = res.arbitrations.find(
      (a) => a.kind === 'ENTITY_MERGE' && a.projectId === cluster.projectId,
    );
    expect(mergeArb).toBeDefined();
    expect(mergeArb!.options.map((o) => o.optionId)).toEqual(['merge', 'keep_separate']);
    expect(mergeArb!.recommendedOptionId).toBe('merge');
  });

  it('detects generic algorithmic Prototype Fission on novel unseen prototype -> specialized sibling systems', () => {
    const bundle = buildBundleFromSpecs([
      {
        month: 1,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: '通用光学检测系统原型',
        cleanedText: '通用光学检测系统原型：完成相机标定与缺陷识别基础框架原型',
        itemizedDays: 4,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: '晶圆光学检测系统',
        cleanedText: '晶圆光学检测系统：适配前道晶圆表面微裂纹检测流程',
        itemizedDays: 5,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 1,
        extractedTitleHint: '封装光学检测系统',
        cleanedText: '封装光学检测系统：适配后道先进封装焊球缺陷检测流程',
        itemizedDays: 5,
      },
    ]);

    const res = disambiguateProjects(bundle);
    expect(res.clusters).toHaveLength(3);

    const parent = res.clusters.find((c) => c.canonicalName.includes('通用光学检测系统原型'));
    const child1 = res.clusters.find((c) => c.canonicalName.includes('晶圆光学检测系统'));
    const child2 = res.clusters.find((c) => c.canonicalName.includes('封装光学检测系统'));

    expect(parent).toBeDefined();
    expect(child1).toBeDefined();
    expect(child2).toBeDefined();
    expect(child1!.parentProjectId).toBe(parent!.projectId);
    expect(child2!.parentProjectId).toBe(parent!.projectId);
    expect(parent!.childProjectIds).toEqual(
      expect.arrayContaining([child1!.projectId, child2!.projectId]),
    );
  });

  it('applies LlmDisambiguationPatch immutably for merges, renames, and fissions while refreshing cluster arbitrations', () => {
    const bundle = buildBundleFromSpecs([
      {
        month: 1,
        section: 'actual',
        categoryId: 5,
        itemIndex: 0,
        extractedTitleHint: '半导体设备调研',
        cleanedText: '半导体设备调研：收集光刻与刻蚀供应链资料',
        itemizedDays: 3,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: 'ChipScope情报库',
        cleanedText: 'ChipScope情报库：搭建结构化检索前端与接口',
        itemizedDays: 6,
      },
      {
        month: 3,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: '刻蚀机子库',
        cleanedText: '刻蚀机子库：拆分独立刻蚀工艺参数管理模块',
        itemizedDays: 4,
      },
    ]);

    const base = disambiguateProjects(bundle);
    expect(base.clusters).toHaveLength(3);
    const [c1, c2, c3] = base.clusters;

    const patched = applyLlmDisambiguationPatch(base, {
      merges: [
        {
          targetCanonicalName: '半导体装备情报平台（ChipScope）',
          shortCode: 'ChipScope',
          sourceProjectIds: [c1.projectId, c2.projectId],
          primaryCategoryId: 6,
          rationale: 'LLM识别早期半导体设备调研为ChipScope情报库前身',
        },
      ],
      renames: [
        {
          projectId: c3.projectId,
          canonicalName: 'ChipScope刻蚀工艺参数子系统',
          shortCode: 'ChipScope-Etch',
        },
      ],
      fissions: [
        {
          parentProjectId: c2.projectId,
          childProjectIds: [c3.projectId],
          rationale: '由主情报库拆分出独立刻蚀子系统',
        },
      ],
    });

    expect(base.clusters).toHaveLength(3);
    expect(patched.clusters).toHaveLength(2);

    const mergedParent = patched.clusters.find((c) => c.shortCode === 'ChipScope');
    const renamedChild = patched.clusters.find((c) => c.shortCode === 'ChipScope-Etch');
    expect(mergedParent).toBeDefined();
    expect(renamedChild).toBeDefined();

    expect(mergedParent!.canonicalName).toBe('半导体装备情报平台（ChipScope）');
    expect(mergedParent!.actualSpans).toHaveLength(2);
    expect(mergedParent!.observedCategories).toEqual([5, 6]);
    expect(mergedParent!.childProjectIds).toContain(renamedChild!.projectId);
    expect(renamedChild!.parentProjectId).toBe(mergedParent!.projectId);

    const drift = patched.arbitrations.find(
      (a) => a.kind === 'CATEGORY_DRIFT' && a.projectId === mergedParent!.projectId,
    );
    expect(drift).toBeDefined();
  });

  it('integrates end-to-end with real monthly_01..10.xlsx and chenshi_2025_annual.docx fixtures', async () => {
    const fixturesDir = path.resolve(process.cwd(), 'tests/fixtures');
    const xlsxNames = fs
      .readdirSync(fixturesDir)
      .filter((f) => /^monthly_\d+\.xlsx$/.test(f))
      .sort();

    const monthlyFiles = xlsxNames.map((filename) => ({
      filename,
      buffer: new Uint8Array(fs.readFileSync(path.join(fixturesDir, filename))),
    }));
    const priorBuf = new Uint8Array(
      fs.readFileSync(path.join(fixturesDir, 'chenshi_2025_annual.docx')),
    );

    const bundle = await ingestMonthlyFiles(monthlyFiles, 2026);
    const priorBaseline = await parsePriorAnnualDocx(priorBuf);
    const res = disambiguateProjects(bundle, priorBaseline);

    // 1. Exact span partition invariant: every non-discarded actual span appears once
    const totalRawActual = bundle.reports.reduce((acc, r) => acc + r.actualItems.length, 0);
    const clusteredActualIds = res.clusters.flatMap((c) => c.actualSpans.map((s) => s.spanId));
    expect(new Set(clusteredActualIds).size).toBe(clusteredActualIds.length);
    expect(clusteredActualIds.length + res.discardedSpanIds.length).toBe(totalRawActual);

    // 2. Plan spans never leak into actualSpans
    expect(res.clusters.every((c) => c.actualSpans.every((s) => s.section === 'actual'))).toBe(
      true,
    );
    expect(
      res.clusters.every((c) => c.planBridgeSpans.every((s) => s.section === 'plan')),
    ).toBe(true);

    // 3. Key real trajectories verified on real ExcelJS parsed items
    const mdes = res.clusters.find((c) => c.canonicalName === '医疗器械产业数据系统（MDES）');
    expect(mdes).toBeDefined();
    expect(mdes!.observedCategories).toEqual([5, 6]);

    const iteiResearch = res.clusters.find(
      (c) => c.canonicalName === 'AI综述与研究报告生成平台（ITEIResearch）',
    );
    expect(iteiResearch).toBeDefined();
    expect(iteiResearch!.planBridgeSpans.some((p) => p.cleanedText.includes('ITEIResearch'))).toBe(
      true,
    );

    const proto = res.clusters.find((c) => c.canonicalName === '高质量专项管理系统原型');
    expect(proto).toBeDefined();
    expect(proto!.childProjectIds).toHaveLength(4);
  });

  it('[P1-D] generates content-stable order-independent projectIds when earlier months are backfilled with new projects', () => {
    const { bundle: fullFixture, priorBaseline } = buildChenShi2026RealFixture();
    const reports3to10 = fullFixture.reports.filter((r) => r.month >= 3);
    const anomalies3to10 = fullFixture.allAnomalies.filter((a) => (a.month ?? 3) >= 3);

    const bundle3to10: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [3, 4, 5, 6, 7, 8, 9, 10],
      missingMonths: [1, 2, 11, 12],
      reports: reports3to10,
      allAnomalies: anomalies3to10,
    };

    const res3to10 = disambiguateProjects(bundle3to10, priorBaseline);
    expect(res3to10.clusters.length).toBeGreaterThan(15);

    for (const c of res3to10.clusters) {
      expect(c.projectId).not.toMatch(/^proj_\d{2}_/);
      expect(c.projectId).toMatch(/^proj_.+_[0-9a-f]{6}(?:_\d+)?$/);
    }

    const backfilledEarlyBundle = buildBundleFromSpecs([
      {
        month: 1,
        section: 'actual',
        categoryId: 1,
        itemIndex: 0,
        extractedTitleHint: '超快激光微纳加工预研',
        cleanedText: '超快激光微纳加工预研：完成飞秒光路选型论证与实验台调研',
        itemizedDays: 6,
        categoryCellDays: 10,
      },
      {
        month: 1,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: '洁净室温湿度监控脚本',
        cleanedText: '洁净室温湿度监控脚本：编写温湿度异常告警守护进程',
        itemizedDays: 4,
        categoryCellDays: 10,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 3,
        itemIndex: 0,
        extractedTitleHint: '低温真空测试舱校准合同',
        cleanedText: '低温真空测试舱校准合同：完成真空度曲线标定与复测记录',
        itemizedDays: 8,
        categoryCellDays: 8,
      },
    ]);

    const combinedBundle: IngestionBundle = {
      year: 2026,
      employeeName: '陈实',
      coveredMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
      missingMonths: [11, 12],
      reports: [...backfilledEarlyBundle.reports, ...reports3to10],
      allAnomalies: anomalies3to10,
    };

    const res1to10 = disambiguateProjects(combinedBundle, priorBaseline);
    expect(res1to10.clusters.length).toBe(res3to10.clusters.length + 3);

    const idByCanonicalInCombined = new Map(
      res1to10.clusters.map((c) => [c.canonicalName, c.projectId]),
    );

    for (const c3 of res3to10.clusters) {
      expect(idByCanonicalInCombined.get(c3.canonicalName)).toBe(c3.projectId);
    }
  });

  it('[P1-D] resolves cluster projectId via anchorSpanIds and preserves manual renames, merges, and fissions when new monthly spans shift representative names', () => {
    const initialBundle = buildBundleFromSpecs([
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: '工业网关采集程序',
        cleanedText: '工业网关采集程序：完成Modbus协议解析与边缘缓存模块开发',
        itemizedDays: 4,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 5,
        itemIndex: 0,
        extractedTitleHint: '半导体设备早期调研',
        cleanedText: '半导体设备早期调研：收集光刻与刻蚀供应链清单',
        itemizedDays: 3,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 1,
        extractedTitleHint: '晶圆缺陷标注小工具',
        cleanedText: '晶圆缺陷标注小工具：完成前端画布框选功能',
        itemizedDays: 2,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 2,
        extractedTitleHint: '刻蚀工艺参数原型',
        cleanedText: '刻蚀工艺参数原型：搭建腔体射频参数录入界面',
        itemizedDays: 3,
      },
    ]);

    const baseInitial = disambiguateProjects(initialBundle, null);
    const gatewayInitial = baseInitial.clusters.find((c) =>
      c.canonicalName.includes('工业网关采集程序'),
    )!;
    const semiInitial = baseInitial.clusters.find((c) =>
      c.canonicalName.includes('半导体设备早期调研'),
    )!;
    const defectInitial = baseInitial.clusters.find((c) =>
      c.canonicalName.includes('晶圆缺陷标注小工具'),
    )!;
    const etchInitial = baseInitial.clusters.find((c) =>
      c.canonicalName.includes('刻蚀工艺参数原型'),
    )!;

    // Direct unit checks on resolveClusterProjectId 4-tier priority
    expect(
      resolveClusterProjectId(baseInitial.clusters, {
        projectId: gatewayInitial.projectId,
        anchorSpanIds: semiInitial.actualSpans.map((s) => s.spanId),
        canonicalName: etchInitial.canonicalName,
      }),
    ).toBe(gatewayInitial.projectId);

    expect(
      resolveClusterProjectId(baseInitial.clusters, {
        projectId: 'proj_stale_nonexistent_000000',
        anchorSpanIds: semiInitial.actualSpans.map((s) => s.spanId),
        canonicalName: etchInitial.canonicalName,
      }),
    ).toBe(semiInitial.projectId);

    expect(
      resolveClusterProjectId(baseInitial.clusters, {
        projectId: 'proj_stale_nonexistent_000000',
        anchorSpanIds: ['M99#actual.cat1.i9'],
        canonicalName: '刻蚀工艺参数原型',
      }),
    ).toBe(etchInitial.projectId);

    expect(
      resolveClusterProjectId(baseInitial.clusters, {
        projectId: 'proj_stale_nonexistent_000000',
        anchorSpanIds: ['M99#actual.cat1.i9'],
        canonicalName: '不存在的项目名称',
      }),
    ).toBeNull();

    // Saved user patch recorded at Month 2 with anchorSpanIds attached
    const savedUserPatch = {
      renames: [
        {
          projectId: gatewayInitial.projectId,
          canonicalName: '智能边缘网关平台（人工核定）',
          shortCode: 'SmartEdge',
          anchorSpanIds: gatewayInitial.actualSpans.map((s) => s.spanId),
        },
      ],
      merges: [
        {
          sourceProjectIds: [semiInitial.projectId, defectInitial.projectId],
          targetCanonicalName: '半导体装备与检测情报平台',
          shortCode: 'ChipScope',
          primaryCategoryId: 6 as ITEICategoryId,
          rationale: '用户手动合并半导体调研与晶圆标注模块',
          anchorSpanIds: [
            ...semiInitial.actualSpans.map((s) => s.spanId),
            ...defectInitial.actualSpans.map((s) => s.spanId),
          ],
        },
      ],
      fissions: [
        {
          parentProjectId: semiInitial.projectId,
          childProjectIds: [etchInitial.projectId],
          rationale: '用户指定刻蚀参数子系统继承自半导体情报平台',
          parentAnchorSpanIds: semiInitial.actualSpans.map((s) => s.spanId),
          childAnchorSpanIds: [etchInitial.actualSpans.map((s) => s.spanId)],
        },
      ],
    };

    // Now Month 1 is backfilled AND Month 2 plans + Month 3 actuals introduce newer aliases
    // that shift chooseRepresentativeName (and therefore change base cluster projectIds!)
    const expandedBundle = buildBundleFromSpecs([
      {
        month: 1,
        section: 'actual',
        categoryId: 1,
        itemIndex: 0,
        extractedTitleHint: '年初独立纵向预研',
        cleanedText: '年初独立纵向预研：完成立项论证材料',
        itemizedDays: 5,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: '工业网关采集程序',
        cleanedText: '工业网关采集程序：完成Modbus协议解析与边缘缓存模块开发',
        itemizedDays: 4,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 5,
        itemIndex: 0,
        extractedTitleHint: '半导体设备早期调研',
        cleanedText: '半导体设备早期调研：收集光刻与刻蚀供应链清单',
        itemizedDays: 3,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 1,
        extractedTitleHint: '晶圆缺陷标注小工具',
        cleanedText: '晶圆缺陷标注小工具：完成前端画布框选功能',
        itemizedDays: 2,
      },
      {
        month: 2,
        section: 'actual',
        categoryId: 6,
        itemIndex: 2,
        extractedTitleHint: '刻蚀工艺参数原型',
        cleanedText: '刻蚀工艺参数原型：搭建腔体射频参数录入界面',
        itemizedDays: 3,
      },
      {
        month: 2,
        section: 'plan',
        categoryId: 6,
        itemIndex: 0,
        cleanedText: '工业网关采集程序（EdgeLink边缘总线）：完成现场联调与云端数据接入',
      },
      {
        month: 2,
        section: 'plan',
        categoryId: 5,
        itemIndex: 0,
        cleanedText: '半导体设备早期调研（ChipScope情报中心）：上线供应链检索库',
      },
      {
        month: 2,
        section: 'plan',
        categoryId: 6,
        itemIndex: 1,
        cleanedText: '刻蚀工艺参数原型（EtchParam刻蚀参数库）：完成正式版部署',
      },
      {
        month: 3,
        section: 'actual',
        categoryId: 6,
        itemIndex: 0,
        extractedTitleHint: 'EdgeLink边缘总线',
        cleanedText: 'EdgeLink边缘总线：完成现场联调与云端数据接入',
        itemizedDays: 5,
      },
      {
        month: 3,
        section: 'actual',
        categoryId: 5,
        itemIndex: 0,
        extractedTitleHint: 'ChipScope情报中心',
        cleanedText: 'ChipScope情报中心：上线光刻与刻蚀供应链检索库',
        itemizedDays: 6,
      },
      {
        month: 3,
        section: 'actual',
        categoryId: 6,
        itemIndex: 1,
        extractedTitleHint: 'EtchParam刻蚀参数库',
        cleanedText: 'EtchParam刻蚀参数库：完成正式版射频参数库部署',
        itemizedDays: 4,
      },
    ]);

    const baseExpanded = disambiguateProjects(expandedBundle, null);
    // Confirm representative names evolved in Month 3, changing the base projectIds
    expect(
      baseExpanded.clusters.some((c) => c.projectId === gatewayInitial.projectId),
    ).toBe(false);
    expect(
      baseExpanded.clusters.some((c) => c.projectId === semiInitial.projectId),
    ).toBe(false);
    expect(
      baseExpanded.clusters.some((c) => c.projectId === etchInitial.projectId),
    ).toBe(false);
    // While defectInitial had no Month 3 alias change, so its content-stable projectId stayed identical!
    expect(
      baseExpanded.clusters.some((c) => c.projectId === defectInitial.projectId),
    ).toBe(true);

    const patchedExpanded = applyLlmDisambiguationPatch(baseExpanded, savedUserPatch);

    const renamedGateway = patchedExpanded.clusters.find(
      (c) => c.canonicalName === '智能边缘网关平台（人工核定）',
    );
    expect(renamedGateway).toBeDefined();
    expect(renamedGateway!.shortCode).toBe('SmartEdge');
    expect(renamedGateway!.actualSpans.map((s) => s.month)).toEqual([2, 3]);

    const mergedPlatform = patchedExpanded.clusters.find(
      (c) => c.canonicalName === '半导体装备与检测情报平台',
    );
    expect(mergedPlatform).toBeDefined();
    expect(mergedPlatform!.primaryCategoryId).toBe(6);
    // Includes 2 spans from semi/ChipScope (M02 + M03) + 1 span from defectInitial (M02) = 3 spans!
    expect(mergedPlatform!.actualSpans).toHaveLength(3);

    const etchChild = patchedExpanded.clusters.find((c) =>
      c.canonicalName.includes('EtchParam刻蚀参数库'),
    );
    expect(etchChild).toBeDefined();
    expect(etchChild!.parentProjectId).toBe(mergedPlatform!.projectId);
    expect(mergedPlatform!.childProjectIds).toContain(etchChild!.projectId);
  });

  it('[P2-F] preserves pre-parsed priorBaseline in runAnnualSynthesisPipeline when priorDocxBuffer is null on subsequent month appends', async () => {
    const fixturesDir = path.resolve(process.cwd(), 'tests/fixtures');
    const priorBuf = new Uint8Array(
      fs.readFileSync(path.join(fixturesDir, 'chenshi_2025_annual.docx')),
    );
    const parsedBaseline = await parsePriorAnnualDocx(priorBuf);
    const customBaseline: PriorDocxBaseline = {
      ...parsedBaseline,
      department: '智能传感与仪器创新中心',
      jobTitle: '高级工程师',
    };

    const m01File = {
      filename: 'monthly_01.xlsx',
      buffer: new Uint8Array(fs.readFileSync(path.join(fixturesDir, 'monthly_01.xlsx'))),
    };
    const m02File = {
      filename: 'monthly_02.xlsx',
      buffer: new Uint8Array(fs.readFileSync(path.join(fixturesDir, 'monthly_02.xlsx'))),
    };

    // Step 1: Initial build producing seedReports
    const initialBundle = await ingestMonthlyFiles([m01File], 2026);

    // Step 2: Simulate snapshot/IndexedDB-restored workspace (seedReports + priorBaseline, but priorDocxBuffer is null)
    // appending Month 2
    const rebuiltState = await runAnnualSynthesisPipeline({
      monthlyFiles: [m02File],
      seedReports: initialBundle.reports,
      priorDocxBuffer: null,
      priorBaseline: customBaseline,
      metaOverrides: {
        year: 2026,
      },
    });

    expect(rebuiltState.priorBaseline).not.toBeNull();
    expect(rebuiltState.priorBaseline).toEqual(customBaseline);
    expect(rebuiltState.bundle.coveredMonths).toEqual([1, 2]);
    expect(rebuiltState.resolvedMeta.department).toBe('智能传感与仪器创新中心');
    expect(rebuiltState.resolvedMeta.jobTitle).toBe('高级工程师');

    // Prior-year baseline continuity rationale is preserved on continuing projects (e.g. 22超声 / 医养康一体化)
    const alignedCluster = rebuiltState.disambiguation.clusters.find((c) =>
      c.mergeRationale.includes('年度考核表延续项目基线'),
    );
    expect(alignedCluster).toBeDefined();
  });
});
