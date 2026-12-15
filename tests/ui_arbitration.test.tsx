// @vitest-environment happy-dom
import React from 'react';
import fs from 'node:fs';
import path from 'node:path';
import { describe, it, expect, vi, afterEach } from 'vitest';
import {
  render,
  screen,
  fireEvent,
  cleanup,
  within,
  waitFor,
} from '@testing-library/react';
import { AppHeader } from '../src/ui/AppHeader';
import { StepUploadAndMeta } from '../src/ui/StepUploadAndMeta';
import { StepArbitrationDesk } from '../src/ui/StepArbitrationDesk';
import {
  ITEI_CATEGORIES,
  type ArbitrationItem,
  type IngestionBundle,
  type MonthlyFileInput,
  type UserMetaSupplement,
} from '../src/core/contract';

afterEach(() => {
  cleanup();
});

const SAMPLE_META: UserMetaSupplement = {
  year: 2026,
  employeeName: '陈实',
  department: '传感与仪器中心',
  jobTitle: '工程师',
  annualGoalsOverviewOverride: '推进医疗装备产业数据平台与纵向课题研发',
  horizontalContractCount: 2,
  horizontalRevenueWan: 48.5,
  attachments: [],
};

const SAMPLE_BUNDLE: IngestionBundle = {
  year: 2026,
  employeeName: '陈实',
  coveredMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
  missingMonths: [11, 12],
  reports: [],
  allAnomalies: [
    {
      id: 'anom-1',
      type: 'HOURS_MISMATCH',
      severity: 'error',
      month: 7,
      categoryId: 6,
      cellRef: 'B8',
      message: '7月 B8 分项工时之和 12 天与 C8 分类小计 5 天不一致',
      cellDays: 5,
      itemizedSumDays: 12,
      recommendedDays: 12,
    },
    {
      id: 'anom-2',
      type: 'MISSING_MONTHS',
      severity: 'warning',
      message: '全年缺失 11、12 月份考评表',
    },
  ],
};

const SAMPLE_CATEGORIES_SUMMARY = ITEI_CATEGORIES.map((cat, idx) => ({
  categoryId: cat.id,
  name: cat.name,
  reportedDays: idx === 0 ? 60 : idx === 5 ? 45 : 10,
  reconciledDays: idx === 0 ? 60 : idx === 5 ? 52 : 10,
}));

const SAMPLE_TOTAL_DAYS = SAMPLE_CATEGORIES_SUMMARY.reduce(
  (acc, item) => acc + item.reconciledDays,
  0,
);

const SAMPLE_ARBITRATIONS: ArbitrationItem[] = [
  {
    id: 'arb-hours-1',
    kind: 'HOURS_CONFLICT',
    title: '7 月实验室和平台运维工时账实冲突',
    summary: 'B8 分项累计 12 天，C8 账面填报 5 天，请核定采信口径。',
    confidence: 0.92,
    month: 7,
    categoryId: 6,
    evidenceSpans: ['M07#actual.cat6.i0', 'M07#actual.cat6.i1'],
    evidenceQuotes: [
      '[7月 B8] (1) 传感器专项管理系统迭代 - 7；(2) MDES 数据清洗 - 5（C8 小计：5 天）',
    ],
    options: [
      {
        optionId: 'opt-itemized',
        label: '采信 B 列分项合计（12 天）',
        description: '按各子项显式标注工时求和核定该类别当月工作量',
        payload: { days: 12 },
      },
      {
        optionId: 'opt-cell',
        label: '采信 C 列分类小计（5 天）',
        description: '保留月报 C8 单元格账面小计并按比例折算子项工时',
        payload: { days: 5 },
      },
    ],
    recommendedOptionId: 'opt-itemized',
    selectedOptionId: 'opt-cell',
  },
  {
    id: 'arb-merge-1',
    kind: 'ENTITY_MERGE',
    title: '医疗器械产业数据系统（MDES）跨月更名归并',
    summary: '检测到 5-10 月多处简称与全称指代同一平台建设任务。',
    confidence: 0.88,
    categoryId: 6,
    projectId: 'proj-mdes',
    evidenceSpans: ['M05#actual.cat5.i0', 'M09#actual.cat6.i0'],
    evidenceQuotes: [
      '[5月 B7] 医疗装备数据调研：梳理 227 项指标 - 6',
      '[9月 B8] 医疗器械产业数据系统/MDES v1.2 部署 - 8',
    ],
    options: [
      {
        optionId: 'opt-merge',
        label: '归并为同一年度项目实体',
        description: '合并历史曾用名并以年末终态名称输出',
        payload: { merge: true },
      },
      {
        optionId: 'opt-split',
        label: '拆分为独立项目条目',
        description: '保留各月原始项目名称分别列示',
        payload: { merge: false },
      },
    ],
    recommendedOptionId: 'opt-merge',
    selectedOptionId: 'opt-merge',
  },
  {
    id: 'arb-drift-1',
    kind: 'CATEGORY_DRIFT',
    title: 'MDES 项目跨业务类别游移归口',
    summary: '该项目在 5-6 月填报于政府支撑，7-10 月填报于实验室和平台运维。',
    confidence: 0.85,
    categoryId: 6,
    projectId: 'proj-mdes',
    evidenceSpans: ['M06#actual.cat5.i0', 'M10#actual.cat6.i0'],
    evidenceQuotes: ['[6月 B7] 注册数据调研 - 5', '[10月 B8] MDES 平台运维 - 6'],
    options: [
      {
        optionId: 'opt-cat6',
        label: '统一归口至（6）实验室和平台运维',
        description: '早期调研工时随项目主归属划转，保持项目叙事完整',
        payload: { targetCategoryId: 6 },
      },
      {
        optionId: 'opt-keep-cat',
        label: '保留各月原填报类别工时',
        description: '工时留存原类别，正文在主归属类别集中叙述',
        payload: { targetCategoryId: 0 },
      },
    ],
    recommendedOptionId: 'opt-cat6',
    selectedOptionId: 'opt-cat6',
  },
  {
    id: 'arb-frag-1',
    kind: 'FRAGMENT_DISCARD',
    title: '7 月政府支撑残缺半截废片清理',
    summary: '检测到疑似未写完的残缺短语“(1) 原子级”，无关联工时与后续下文。',
    confidence: 0.96,
    month: 7,
    categoryId: 5,
    evidenceSpans: ['M07#actual.cat5.i0'],
    evidenceQuotes: ['[7月 B7] (1) 原子级'],
    options: [
      {
        optionId: 'opt-discard',
        label: '作为残缺废片剔除',
        description: '不纳入年度考核表正文，记入审计溯源日志',
        payload: { discard: true },
      },
      {
        optionId: 'opt-retain',
        label: '保留原始文本片段',
        description: '原样保留至政府支撑草稿段供人工补全',
        payload: { discard: false },
      },
    ],
    recommendedOptionId: 'opt-discard',
    selectedOptionId: 'opt-discard',
  },
];

describe('AppHeader (ITEI Design System Banner & Numbered Navigation)', () => {
  it('renders institutional header, numbered steps 01/02/03, and respects step guards', () => {
    const onStepChange = vi.fn();
    const onTriggerLlmEnhance = vi.fn();

    render(
      <AppHeader
        activeStep={1}
        onStepChange={onStepChange}
        canEnterStep2={true}
        canEnterStep3={false}
        llmStatus="ready"
        onTriggerLlmEnhance={onTriggerLlmEnhance}
      />,
    );

    expect(screen.getByRole('banner')).toBeTruthy();
    expect(screen.getByText('ITEI')).toBeTruthy();
    expect(screen.getByText(/月报导入与元数据补录/)).toBeTruthy();
    expect(screen.getByText(/语义消歧与工时仲裁/)).toBeTruthy();
    expect(screen.getByText(/修订溯源预览与三端导出/)).toBeTruthy();
    expect(screen.getByText('01')).toBeTruthy();
    expect(screen.getByText('02')).toBeTruthy();
    expect(screen.getByText('03')).toBeTruthy();

    const step2Btn = screen.getByRole('button', {
      name: /02.*语义消歧与工时仲裁/,
    });
    const step3Btn = screen.getByRole('button', {
      name: /03.*修订溯源预览与三端导出/,
    });

    expect((step2Btn as HTMLButtonElement).disabled).toBe(false);
    expect((step3Btn as HTMLButtonElement).disabled).toBe(true);

    fireEvent.click(step2Btn);
    expect(onStepChange).toHaveBeenCalledWith(2);

    fireEvent.click(step3Btn);
    expect(onStepChange).toHaveBeenCalledTimes(1);

    const llmBtn = screen.getByRole('button', { name: /语义增强/ });
    fireEvent.click(llmBtn);
    expect(onTriggerLlmEnhance).toHaveBeenCalledTimes(1);
  });

  it('marks completed and active steps properly when activeStep is 2', () => {
    render(
      <AppHeader
        activeStep={2}
        onStepChange={vi.fn()}
        canEnterStep2={true}
        canEnterStep3={true}
        llmStatus="offline"
      />,
    );

    const step2Btn = screen.getByRole('button', {
      name: /02.*语义消歧与工时仲裁/,
    });
    expect(step2Btn.getAttribute('aria-current')).toBe('step');
    expect(screen.getByText(/离线确定性引擎/)).toBeTruthy();
  });
});

describe('StepUploadAndMeta (Step 01 Ingestion & Structured Metadata)', () => {
  it('renders 1..12 month coverage grid, demo loader button, anomalies, and edits metadata fields', () => {
    const onUploadMonthly = vi.fn();
    const onUploadPriorDocx = vi.fn();
    const onLoadDemoSample = vi.fn();
    const onChangeMeta = vi.fn();
    const onProceed = vi.fn();

    const files: MonthlyFileInput[] = [
      { filename: '2026-01-陈实.xlsx', buffer: new Uint8Array([1, 2, 3]) },
    ];

    render(
      <StepUploadAndMeta
        files={files}
        priorFileName="陈实2025年度年终总结.docx"
        meta={SAMPLE_META}
        bundle={SAMPLE_BUNDLE}
        onUploadMonthly={onUploadMonthly}
        onUploadPriorDocx={onUploadPriorDocx}
        onLoadDemoSample={onLoadDemoSample}
        onChangeMeta={onChangeMeta}
        onProceed={onProceed}
        isProcessing={false}
      />,
    );

    for (let m = 1; m <= 12; m += 1) {
      expect(screen.getByText(`${m}月`)).toBeTruthy();
    }

    expect(screen.getByText(/陈实2025年度年终总结\.docx/)).toBeTruthy();
    expect(screen.getByText(/错误：/)).toBeTruthy();
    expect(screen.getByText(/待确认：/)).toBeTruthy();

    const demoBtn = screen.getByRole('button', {
      name: /加载陈实 2026（1-10月）实测样本/,
    });
    fireEvent.click(demoBtn);
    expect(onLoadDemoSample).toHaveBeenCalledTimes(1);

    const nameInput = screen.getByLabelText(/姓名/) as HTMLInputElement;
    expect(nameInput.value).toBe('陈实');
    fireEvent.change(nameInput, { target: { value: '陈实（核定）' } });
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({
        employeeName: '陈实（核定）',
      }),
    );

    const deptInput = screen.getByLabelText(/部门/) as HTMLInputElement;
    fireEvent.change(deptInput, { target: { value: '标准与检测中心' } });
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({
        department: '标准与检测中心',
      }),
    );

    const titleInput = screen.getByLabelText(/技术职务/) as HTMLInputElement;
    fireEvent.change(titleInput, { target: { value: '高级工程师' } });
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({
        jobTitle: '高级工程师',
      }),
    );

    const yearInput = screen.getByLabelText(/年度/) as HTMLInputElement;
    fireEvent.change(yearInput, { target: { value: '2027' } });
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({
        year: 2027,
      }),
    );

    const goalsInput = screen.getByLabelText(
      /年初重点目标覆写/,
    ) as HTMLTextAreaElement;
    fireEvent.change(goalsInput, { target: { value: '完成新年度重点建设任务' } });
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({
        annualGoalsOverviewOverride: '完成新年度重点建设任务',
      }),
    );

    const contractCountInput = screen.getByLabelText(
      /横向项目项数/,
    ) as HTMLInputElement;
    fireEvent.change(contractCountInput, { target: { value: '5' } });
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({
        horizontalContractCount: 5,
      }),
    );

    const revenueInput = screen.getByLabelText(/合同到款额/) as HTMLInputElement;
    fireEvent.change(revenueInput, { target: { value: '126.8' } });
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({
        horizontalRevenueWan: 126.8,
      }),
    );

    const proceedBtn = screen.getByRole('button', {
      name: /进入语义消歧与工时仲裁/,
    });
    fireEvent.click(proceedBtn);
    expect(onProceed).toHaveBeenCalledTimes(1);
  });

  it('handles monthly .xlsx, prior .docx, and PNG/JPG screenshot attachment uploads and edits', async () => {
    const onUploadMonthly = vi.fn();
    const onUploadPriorDocx = vi.fn();
    const onChangeMeta = vi.fn();

    const metaWithAttachment: UserMetaSupplement = {
      ...SAMPLE_META,
      attachments: [
        {
          filename: 'mdes-dashboard.png',
          mimeType: 'image/png',
          data: new Uint8Array([137, 80, 78, 71]),
          caption: 'MDES 系统界面',
        },
      ],
    };

    render(
      <StepUploadAndMeta
        files={[]}
        priorFileName={null}
        meta={metaWithAttachment}
        bundle={null}
        onUploadMonthly={onUploadMonthly}
        onUploadPriorDocx={onUploadPriorDocx}
        onChangeMeta={onChangeMeta}
        onProceed={vi.fn()}
        isProcessing={false}
      />,
    );

    const xlsxInput = screen.getByLabelText(/选择月度考评表 \.xlsx 文件/);
    const mockXlsx = new File([new Uint8Array([80, 75, 3, 4])], '2026年3月陈实.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    fireEvent.change(xlsxInput, { target: { files: [mockXlsx] } });
    await waitFor(() => {
      expect(onUploadMonthly).toHaveBeenCalledTimes(1);
    });
    expect(onUploadMonthly.mock.calls[0][0][0].filename).toBe('2026年3月陈实.xlsx');

    const docxInput = screen.getByLabelText(/选择上年考核表 \.docx 基线文件/);
    const mockDocx = new File([new Uint8Array([80, 75, 3, 4])], '陈实2025.docx', {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    fireEvent.change(docxInput, { target: { files: [mockDocx] } });
    await waitFor(() => {
      expect(onUploadPriorDocx).toHaveBeenCalledWith(
        '陈实2025.docx',
        expect.any(Uint8Array),
      );
    });

    const imgInput = screen.getByLabelText(/上传软件截图附件 PNG 或 JPG/);
    const mockImg = new File([new Uint8Array([255, 216, 255])], 'screen2.jpg', {
      type: 'image/jpeg',
    });
    fireEvent.change(imgInput, { target: { files: [mockImg] } });
    await waitFor(() => {
      expect(onChangeMeta).toHaveBeenCalledWith(
        expect.objectContaining({
          attachments: expect.arrayContaining([
            expect.objectContaining({ filename: 'mdes-dashboard.png' }),
            expect.objectContaining({
              filename: 'screen2.jpg',
              mimeType: 'image/jpeg',
            }),
          ]),
        }),
      );
    });

    const captionInput = screen.getByLabelText('附件图注 mdes-dashboard.png');
    fireEvent.change(captionInput, { target: { value: 'MDES 2026 年度总览大屏' } });
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({
        attachments: [
          expect.objectContaining({
            filename: 'mdes-dashboard.png',
            caption: 'MDES 2026 年度总览大屏',
          }),
        ],
      }),
    );

    const removeBtn = screen.getByRole('button', {
      name: '移除附件 mdes-dashboard.png',
    });
    fireEvent.click(removeBtn);
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({
        attachments: [],
      }),
    );
  });
});

describe('StepArbitrationDesk (Step 02 KPI Conservation, Filtering & Arbitration)', () => {
  it('renders KPI conservation strip, 8-category table, filter tabs, radio options, and accept-all action', () => {
    const onSelectOption = vi.fn();
    const onAcceptAllRecommended = vi.fn();
    const onBack = vi.fn();
    const onProceedToPreview = vi.fn();

    render(
      <StepArbitrationDesk
        arbitrations={SAMPLE_ARBITRATIONS}
        categoriesSummary={SAMPLE_CATEGORIES_SUMMARY}
        totalAnnualDays={SAMPLE_TOTAL_DAYS}
        onSelectOption={onSelectOption}
        onAcceptAllRecommended={onAcceptAllRecommended}
        onBack={onBack}
        onProceedToPreview={onProceedToPreview}
      />,
    );

    expect(screen.getByText(/核定全年总工作量/)).toBeTruthy();
    expect(screen.getByText(/100% 算术守恒/)).toBeTruthy();
    expect(
      screen.getAllByText(new RegExp(`${SAMPLE_TOTAL_DAYS}`)).length,
    ).toBeGreaterThan(0);

    for (const cat of ITEI_CATEGORIES) {
      expect(screen.getAllByText(new RegExp(cat.name)).length).toBeGreaterThan(0);
    }

    const acceptAllBtn = screen.getByRole('button', {
      name: /全部采用推荐裁决/,
    });
    fireEvent.click(acceptAllBtn);
    expect(onAcceptAllRecommended).toHaveBeenCalledTimes(1);

    const arbCard = screen.getByTestId('arb-item-arb-hours-1');
    const recommendedRadio = within(arbCard).getByRole('radio', {
      name: /采信 B 列分项合计（12 天）/,
    });
    fireEvent.click(recommendedRadio);
    expect(onSelectOption).toHaveBeenCalledWith('arb-hours-1', 'opt-itemized');

    const mergeTab = screen.getByRole('tab', { name: /跨月更名归并/ });
    fireEvent.click(mergeTab);
    expect(
      screen.getByText('医疗器械产业数据系统（MDES）跨月更名归并'),
    ).toBeTruthy();
    expect(screen.queryByText('7 月实验室和平台运维工时账实冲突')).toBeNull();

    const driftTab = screen.getByRole('tab', { name: /跨类别游移/ });
    fireEvent.click(driftTab);
    expect(screen.getByText('MDES 项目跨业务类别游移归口')).toBeTruthy();

    const fragTab = screen.getByRole('tab', { name: /残缺废片/ });
    fireEvent.click(fragTab);
    expect(screen.getByText('7 月政府支撑残缺半截废片清理')).toBeTruthy();

    const conflictTab = screen.getByRole('tab', { name: /工时账实冲突/ });
    fireEvent.click(conflictTab);
    expect(screen.getByText('7 月实验室和平台运维工时账实冲突')).toBeTruthy();

    const allTab = screen.getByRole('tab', { name: /^全部/ });
    fireEvent.click(allTab);
    expect(screen.getAllByTestId(/^arb-item-/).length).toBe(4);

    fireEvent.click(screen.getByRole('button', { name: /返回月报导入/ }));
    expect(onBack).toHaveBeenCalledTimes(1);

    fireEvent.click(screen.getByRole('button', { name: /进入修订溯源预览/ }));
    expect(onProceedToPreview).toHaveBeenCalledTimes(1);
  });

  it('surfaces explicit error status when category reconciled sum deviates from totalAnnualDays', () => {
    render(
      <StepArbitrationDesk
        arbitrations={[]}
        categoriesSummary={SAMPLE_CATEGORIES_SUMMARY}
        totalAnnualDays={SAMPLE_TOTAL_DAYS + 5}
        onSelectOption={vi.fn()}
        onAcceptAllRecommended={vi.fn()}
        onBack={vi.fn()}
        onProceedToPreview={vi.fn()}
      />,
    );

    expect(screen.getByText(/错误：分类核定加总/)).toBeTruthy();
    expect(screen.getByText(/错误：总工时未闭合/)).toBeTruthy();
  });
});

describe('CSP & ITEI Design System Source Audit (NFR-002 & NFR-003)', () => {
  const uiFiles = [
    'src/ui/AppHeader.tsx',
    'src/ui/StepUploadAndMeta.tsx',
    'src/ui/StepArbitrationDesk.tsx',
  ];

  it('contains ZERO inline style={{...}} attributes, ZERO emojis, and ZERO fullwidth exclamation marks', () => {
    const rootDir = path.resolve(__dirname, '..');
    const emojiRegex = /\p{Extended_Pictographic}/u;

    for (const relPath of uiFiles) {
      const fullPath = path.join(rootDir, relPath);
      expect(fs.existsSync(fullPath)).toBe(true);
      const source = fs.readFileSync(fullPath, 'utf8');

      expect(source).not.toContain('style={{');
      expect(source).not.toMatch(/\bstyle\s*=/);
      expect(emojiRegex.test(source)).toBe(false);
      expect(source).not.toContain('！');
      expect(source).toContain('itei-');
      expect(source).toContain('@tabler/icons-react');
    }
  });
});
