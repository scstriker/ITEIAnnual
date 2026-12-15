/**
 * 纯虚构合成示例月报数据集（1–10 月，虚构人员「林远航」）。
 *
 * 安全红线：前端构建产物（dist / dist-iteinav）严禁打包任何真实员工月报或业务原件；
 * 本模块在浏览器内存中按需动态生成 10 份纯虚构 .xlsx 字节流，完整演示跨月演进、
 * 简称归并、跨类归口与工时差异核对等全链路能力。
 */
import ExcelJS from 'exceljs';
import { ITEI_CATEGORIES, type ITEICategoryId, type MonthlyFileInput } from './contract';

interface SyntheticMonthSpec {
  month: number;
  entries: Partial<
    Record<
      ITEICategoryId,
      {
        content: string;
        days: number;
        reportedCellDays?: number;
      }
    >
  >;
  nextMonthPlan?: Partial<Record<ITEICategoryId, string>>;
}

const DEMO_EMPLOYEE_NAME = '林远航';
const DEMO_YEAR = 2026;

const SYNTHETIC_DEMO_MONTHS: readonly SyntheticMonthSpec[] = [
  {
    month: 1,
    entries: {
      1: {
        content: '【24工业MEMS】完成高低温循环寿命试验大纲编制与首批 24 只样片基线标定 - 10',
        days: 10,
      },
      6: {
        content: '(1) 传感器可靠性实验室温湿度巡检与标准源期间核查 - 6\n(2) 传感器测试数据台账需求梳理，初步汇总 42 项核心字段 - 5',
        days: 11,
      },
    },
    nextMonthPlan: {
      1: '推进【24工业MEMS】首轮加速老化试验',
      6: '启动传感器测试数据台账原型设计',
    },
  },
  {
    month: 2,
    entries: {
      1: {
        content: '【24工业MEMS】开展 500 小时高温高湿加速老化试验并记录零点漂移数据 - 9',
        days: 9,
      },
      2: {
        content: '【26智能变送器专项】完成申报指南技术路线调研与立项论证报告初稿 - 7',
        days: 7,
      },
      6: {
        content: '传感器测试数据台账原型界面设计与历史试验表单结构化整理 - 4',
        days: 4,
      },
    },
  },
  {
    month: 3,
    entries: {
      1: {
        content: '【24工业MEMS】完成首轮老化样片失效机理显微分析，形成阶段测试简报 - 8',
        days: 8,
      },
      2: {
        content: '【26智能变送器专项】配合联合体单位完成任务分工与经费概算表定稿 - 6',
        days: 6,
      },
      3: {
        content: '[高端压力变送器自动标定装置研制]：完成多通道压力控制气路选型与硬件方案评审 - 8',
        days: 8,
      },
    },
  },
  {
    month: 4,
    entries: {
      1: {
        content: '【25柔性力敏】开展阵列式触觉传感器动态响应测试工装加工与联调 - 8',
        days: 8,
      },
      3: {
        content: '[高端压力变送器自动标定装置研制]：完成主控采集板卡焊接调试与通讯协议联调 - 9',
        days: 9,
      },
      7: {
        content: '起草《工业智能传感器数字接口通用技术要求》团体标准草案框架与术语章节 - 5',
        days: 5,
      },
    },
  },
  {
    month: 5,
    entries: {
      1: {
        content: '【25柔性力敏】完成 16×16 触觉阵列重复性与迟滞特性测试，采集有效样本 320 组 - 8',
        days: 8,
      },
      5: {
        content: '智能传感器产业测试能力调研：汇总行业典型企业检测需求清单（覆盖 38 家单位） - 6',
        days: 6,
      },
      6: {
        content: '传感器可靠性数据平台（SRDP）数据库表结构设计与导入模块原型研发 - 7',
        days: 7,
      },
    },
    nextMonthPlan: {
      6: '传感器可靠性数据平台（SRDP）接入智能传感器产业测试能力调研数据',
    },
  },
  {
    month: 6,
    entries: {
      1: {
        content: '【24工业MEMS】完成中期检查技术总结报告汇编并顺利通过专家组现场质询 - 9',
        days: 9,
      },
      3: {
        content: '[高端压力变送器自动标定装置研制]：完成上位机自动校准软件 v1.0 联调与温箱联动测试 - 8',
        days: 8,
      },
      5: {
        content: '编制《智能传感器可靠性公共服务能力建设专题支撑报告》并提交主管部门审阅 - 5',
        days: 5,
      },
    },
  },
  {
    month: 7,
    entries: {
      1: {
        content: '【25柔性力敏】完成多温区交叉干扰补偿算法验证，满量程综合误差收敛至 1.2%FS - 9',
        days: 9,
      },
      6: {
        // 预置一处分项和 (6+5=11) 与账面小计 (8) 差异，供用户在「待核对」体验工时差异仲裁
        content:
          '(1) 传感器可靠性数据平台（SRDP）v1.0 测试报告自动归档模块开发 - 6\n(2) 实验室三综合振动台年度计量溯源与夹具维护 - 5',
        days: 11,
        reportedCellDays: 8,
      },
      7: {
        content: '组织《工业智能传感器数字接口通用技术要求》征求意见稿专家研讨会并汇总 26 条修改意见 - 4',
        days: 4,
      },
    },
  },
  {
    month: 8,
    entries: {
      3: {
        content: '[高端压力变送器自动标定装置研制]：完成整机连续 72 小时拷机验证与出厂检验记录归档 - 9',
        days: 9,
      },
      4: {
        content: '[石化装置特种温度传感组件可靠性评估]：完成客户现场工况勘察与技术方案报价书编制 - 5',
        days: 5,
      },
      6: {
        content: '传感器可靠性数据平台（SRDP）v1.1 权限审计与谱系追溯视图迭代开发，累计入库 1,200 份校准记录 - 8',
        days: 8,
      },
    },
  },
  {
    month: 9,
    entries: {
      1: {
        content: '【24工业MEMS】完成 2,000 小时全周期寿命评估数据分析与可靠性增长模型拟合 - 9',
        days: 9,
      },
      3: {
        content: '[高端压力变送器自动标定装置研制]：赴委托方现场完成设备安装调试、操作培训与交付验收 - 7',
        days: 7,
      },
      7: {
        content: '完成《工业智能传感器数字接口通用技术要求》送审稿修改完善与编制说明定稿 - 5',
        days: 5,
      },
    },
  },
  {
    month: 10,
    entries: {
      1: {
        content: '【24工业MEMS】完成课题年度科技报告撰写与第三方检测数据汇交验收准备 - 8',
        days: 8,
      },
      6: {
        content: '传感器可靠性数据平台（SRDP）v1.2 正式上线稳定运行，累计支撑 1,860 份试验与校准档案闭环管理 - 9',
        days: 9,
      },
      8: {
        content: '参加实验室安全生产专项自查与新入职科研人员仪器操作规范培训 - 4',
        days: 4,
      },
    },
  },
];

async function buildSyntheticWorkbook(spec: SyntheticMonthSpec): Promise<MonthlyFileInput> {
  const WorkbookCtor =
    (ExcelJS as unknown as { Workbook: typeof ExcelJS.Workbook }).Workbook ??
    (ExcelJS as unknown as { default: { Workbook: typeof ExcelJS.Workbook } }).default?.Workbook;
  const wb = new WorkbookCtor();
  const ws = wb.addWorksheet(DEMO_EMPLOYEE_NAME);

  const prevMonth = spec.month === 1 ? 12 : spec.month - 1;
  const prevYear = spec.month === 1 ? DEMO_YEAR - 1 : DEMO_YEAR;
  ws.getCell('A1').value = `${prevYear}年${prevMonth}月26日-${DEMO_YEAR}年${spec.month}月25日工作考评表`;
  ws.getCell('A2').value = `姓名：${DEMO_EMPLOYEE_NAME}`;
  ws.getCell('B2').value = '工作内容';
  ws.getCell('C2').value = '工作量';

  let totalDays = 0;
  for (const cat of ITEI_CATEGORIES) {
    const rowIdx = 2 + cat.id;
    const entry = spec.entries[cat.id];
    const text = entry?.content?.trim() ?? '';
    const cellDays = entry ? (entry.reportedCellDays ?? entry.days) : 0;
    totalDays += cellDays;
    ws.getCell(`A${rowIdx}`).value = cat.id;
    ws.getCell(`B${rowIdx}`).value = text ? `${cat.id}. ${cat.name}\n${text}` : `${cat.id}. ${cat.name}`;
    ws.getCell(`C${rowIdx}`).value = cellDays;
  }

  ws.getCell('A11').value = '合计';
  ws.getCell('C11').value = { formula: 'SUM(C3:C10)', result: totalDays };

  ws.getCell('A12').value = '下月工作计划';
  for (const cat of ITEI_CATEGORIES) {
    const planRow = 12 + cat.id;
    const planText = spec.nextMonthPlan?.[cat.id]?.trim() ?? '';
    ws.getCell(`A${planRow}`).value = cat.id;
    ws.getCell(`B${planRow}`).value = planText
      ? `${cat.id}. ${cat.name}\n${planText}`
      : `${cat.id}. ${cat.name}`;
    ws.getCell(`C${planRow}`).value = 0;
  }

  const rawBuf = await wb.xlsx.writeBuffer();
  const mm = String(spec.month).padStart(2, '0');
  return {
    filename: `示例月报_${DEMO_YEAR}年${mm}月_${DEMO_EMPLOYEE_NAME}.xlsx`,
    buffer: new Uint8Array(rawBuf as ArrayBuffer),
  };
}

export async function loadBuiltinDemoMonthlyFiles(): Promise<MonthlyFileInput[]> {
  return Promise.all(SYNTHETIC_DEMO_MONTHS.map((spec) => buildSyntheticWorkbook(spec)));
}
