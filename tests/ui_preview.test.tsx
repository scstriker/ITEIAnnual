// @vitest-environment happy-dom
import React from 'react';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { describe, expect, it, vi, afterEach } from 'vitest';
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { AssessmentWordView } from '../src/ui/AssessmentWordView';
import type {
  CanonicalAnnualLedger,
  CategoryLedger,
  ITEICategoryId,
  RevisionSegment,
} from '../src/core/contract';
import { ITEI_CATEGORIES } from '../src/core/contract';
// @ts-expect-error mjs integration script
import { integrateIntoIteinav } from '../scripts/integrate-into-iteinav.mjs';

afterEach(() => {
  cleanup();
});

function makeMockLedger(overrides?: {
  employeeName?: string;
  year?: number;
  jobTitle?: string;
  selfEvaluation?: string;
  mdesInsertedText?: string;
}): CanonicalAnnualLedger {
  const employeeName = overrides?.employeeName ?? '陈实';
  const year = overrides?.year ?? 2026;
  const jobTitle = overrides?.jobTitle ?? '工程师';
  const selfEvaluation = overrides?.selfEvaluation ?? '工作扎实严谨，注重工具链沉淀。';
  const mdesInsertedText =
    overrides?.mdesInsertedText ??
    '建成医疗器械产业数据系统（MDES），收敛形成 8 类核心指标簇实施规格书并上线运行。';

  const categories = {} as Record<ITEICategoryId, CategoryLedger>;
  const categoryGoals = {} as Record<ITEICategoryId, string>;
  const categorySegments = {} as Record<ITEICategoryId, RevisionSegment[]>;

  for (const def of ITEI_CATEGORIES) {
    categories[def.id] = {
      categoryId: def.id,
      categoryName: def.name,
      fullLabel: def.fullLabel,
      reportedDaysSum: 0,
      itemizedDaysSum: 0,
      reconciledDays: 0,
      projects: [],
      nonProjectDaysAdjustment: 0,
    };
    categoryGoals[def.id] = '';
    categorySegments[def.id] = [];
  }

  categories[1].reconciledDays = 45;
  categories[6].reconciledDays = 110;
  categoryGoals[1] = '推进国家重点研发计划课题执行与验收。';
  categoryGoals[6] = '构建医疗器械产业数据系统（MDES）与科研工具链。';

  const segMdes: RevisionSegment = {
    segmentId: 'seg-mdes',
    projectId: 'proj-mdes',
    categoryId: 6,
    titlePrefix: '【医疗器械产业数据系统（MDES）】',
    deletedEarlyText: '早期阶段（5–6 月）：开展医疗装备数据调研，梳理 227 项基础指标',
    insertedFinalText: mdesInsertedText,
    conciseFinalText: '建成 MDES 系统并完成 8 类指标簇规格书。',
    rawConcatFallbackText: '5 月：医疗装备数据调研；9–10 月：医疗器械产业数据系统开发。',
    mode: 'pending',
    provenance: [
      { spanId: 'M05#actual.cat6.i0', month: 5, cellRef: 'B8', originalCategoryId: 6, quote: '医疗装备数据调研 - 5' },
      { spanId: 'M06#actual.cat5.i0', month: 6, cellRef: 'B7', originalCategoryId: 5, quote: '医疗装备行业数据调研 - 4' },
      { spanId: 'M10#actual.cat6.i2', month: 10, cellRef: 'B8', originalCategoryId: 6, quote: '医疗器械产业数据系统/MDES - 6' },
    ],
    aliasesMerged: ['医疗装备数据调研', '医疗装备行业数据调研', '医疗器械产业数据系统/MDES'],
    phaseBadge: '调研设计(5月) → 系统迭代(10月)',
    rationale: '跨月更名并归入实验室和平台运维，以 10 月终态更新早期调研阶段。',
  };

  categorySegments[6] = [segMdes];

  return {
    meta: {
      year,
      employeeName,
      department: '传感与仪器中心',
      jobTitle,
    },
    coveredMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    missingMonths: [11, 12],
    totalAnnualDays: 155,
    categories,
    projects: [
      {
        projectId: 'proj-mdes',
        canonicalName: '医疗器械产业数据系统（MDES）',
        shortCode: 'MDES',
        aliases: segMdes.aliasesMerged,
        categoryId: 6,
        observedCategories: [5, 6],
        childProjectIds: [],
        activeMonths: [5, 6, 10],
        startPhase: '调研设计',
        currentPhase: '系统迭代',
        phaseTrajectory: [
          { month: 5, phase: '调研设计' },
          { month: 10, phase: '系统迭代' },
        ],
        hasPhaseRegression: false,
        totalDays: 15,
        monthlyMatrix: {},
        latestStateMetrics: [],
        accumulatedDeliverables: [],
        supersededMilestones: [],
        finalMilestoneSummary: segMdes.insertedFinalText,
        allSourceSpanIds: ['M05#actual.cat6.i0', 'M06#actual.cat5.i0', 'M10#actual.cat6.i2'],
      },
    ],
    arbitrations: [],
    anomalies: [],
    ipRecords: [],
    projectSheetRecords: [],
    document: {
      coverYear: year,
      employeeName,
      department: '传感与仪器中心',
      jobTitle,
      goalsOverview: '一是推进高端仪器纵向科研；二是深化医疗装备产业支撑与数字化平台建设。',
      categoryGoals,
      reportOverviewIntro: '围绕医疗装备科研攻关与数字化平台主线开展工作，1–10 月累计工作量 155 天。',
      reportOverviewPillars: '全年重点完成：1）纵向项目推进；2）MDES 数据系统建设。',
      flagshipSupportAchievements: '（1）支撑类：支撑装备工业司行业数据体系梳理。',
      flagshipTechAchievements: '（2）技术类：建成医疗器械产业数据系统（MDES）。',
      categoryExecutionIntro: { 6: '围绕中心科研工具链与产业数据库持续建设：' },
      categorySegments,
      selfEvaluation,
      effortDirections: '一是补齐 11–12 月收官验收；二是深化平台化推广。',
      suggestions: '建议持续推进中心共性科研软件底座统一化。',
      lintFixesApplied: [],
    },
  };
}

describe('AssessmentWordView (Exact 32x10 Word Layout, Editable Cover & Inline Cards)', () => {
  it('renders formal Word A4 cover with inline editing, exact 10-col grid, and Canvas-style inline segment edit & provenance cards', () => {
    const ledger = makeMockLedger();
    const onUpdateSegment = vi.fn();
    const onUpdateDocField = vi.fn();
    const onChangeMeta = vi.fn();

    const { container } = render(
      <AssessmentWordView
        ledger={ledger}
        onUpdateSegment={onUpdateSegment}
        onUpdateDocField={onUpdateDocField}
        onChangeMeta={onChangeMeta}
      />,
    );

    // 封面与 10 列固定宽度网格
    expect(screen.getByText('仪综所2026年度')).toBeDefined();
    expect(screen.getByText('考核表')).toBeDefined();
    expect(screen.getByRole('button', { name: /直达「一、本人述职」正文/ })).toBeDefined();
    expect(container.querySelectorAll('col[class^="itei-wcol-"]').length).toBe(10);

    // 封面字段原地点击修改
    fireEvent.click(screen.getByTitle('点击修改技术职务'));
    const jobInput = screen.getByLabelText('修改封面技术职务') as HTMLInputElement;
    fireEvent.change(jobInput, { target: { value: '高级工程师' } });
    fireEvent.blur(jobInput);
    expect(onChangeMeta).toHaveBeenCalledWith(
      expect.objectContaining({ jobTitle: '高级工程师' }),
    );

    // 严格对齐 Word 考核表第二部分（考核结果 10 列加权网格与签字/公章/备注）
    expect(screen.getByText(/本人签字：/)).toBeDefined();
    expect(screen.getByText('二、考核结果')).toBeDefined();
    expect(screen.getByText('（一）年度考核评价得分')).toBeDefined();
    expect(screen.getByText('本部门职工对干部评价')).toBeDefined();
    expect(screen.getByText('干部年度自评、互评及所领导评价')).toBeDefined();
    expect(screen.getByText('当年中层干部月考核')).toBeDefined();
    expect(screen.getByText('（二）考核领导小组建议考核档次')).toBeDefined();
    expect(screen.getByText('（三）批准年度考核档次')).toBeDefined();
    expect(screen.getByText(/单位公章/)).toBeDefined();
    expect(screen.getByText('备注')).toBeDefined();

    // 0 天空类别仅渲染标题，不写“（0天）”或“无”
    expect(screen.getAllByText('（2）纵向项目申报').length).toBeGreaterThanOrEqual(1);
    expect(screen.queryByText(/纵向项目申报（0天）/)).toBeNull();

    // 主纸张统一为干净正式版式，无待审阅/pending 等工程标签，无右侧旧审阅窗格
    const paper = screen.getByLabelText('仪综所年度考核表正文');
    expect(paper.querySelectorAll('del').length).toBe(0);
    expect(paper.querySelectorAll('ins').length).toBe(0);
    expect(screen.queryByText('待审阅')).toBeNull();
    expect(screen.queryByText('pending')).toBeNull();

    // 点击项目段落原地展开编辑与出处卡，切换版本仅更新本地草稿，点击完成修改后才提交
    fireEvent.click(screen.getByText(/收敛形成 8 类核心指标簇实施规格书并上线运行/));
    const segTextarea = screen.getByLabelText('直接修改文字') as HTMLTextAreaElement;
    fireEvent.click(screen.getByRole('button', { name: '精简版' }));
    expect(segTextarea.value).toBe('建成 MDES 系统并完成 8 类指标簇规格书。');
    expect(onUpdateSegment).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole('button', { name: '月报原句' }));
    expect(segTextarea.value).toBe('5 月：医疗装备数据调研；9–10 月：医疗器械产业数据系统开发。');
    expect(onUpdateSegment).not.toHaveBeenCalled();

    // 展开月报原始出处
    fireEvent.click(screen.getByRole('button', { name: /查看月报原始出处/ }));
    expect(screen.getByText(/5 月 B8/)).toBeDefined();
    expect(screen.getByText(/6 月 B7/)).toBeDefined();

    // 点击完成修改提交当前选中的版本
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(onUpdateSegment).toHaveBeenCalledWith('seg-mdes', { mode: 'reverted' });

    // 原地编辑自由段落（点击完成修改合拢）
    fireEvent.click(screen.getByText('工作扎实严谨，注重工具链沉淀。'));
    const editor = screen.getByLabelText(/编辑：自我评价/) as HTMLTextAreaElement;
    fireEvent.change(editor, { target: { value: '工作扎实严谨，按期完成各项任务。' } });
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(onUpdateDocField).toHaveBeenCalledWith(
      'selfEvaluation',
      '工作扎实严谨，按期完成各项任务。',
    );
  });

  it('defers segment version switches until clicking 完成修改 so Cancel/Escape/toggle never mutates body (P2 #2)', () => {
    const ledger = makeMockLedger();
    const onUpdateSegment = vi.fn();
    const onUpdateDocField = vi.fn();

    render(
      <AssessmentWordView
        ledger={ledger}
        onUpdateSegment={onUpdateSegment}
        onUpdateDocField={onUpdateDocField}
      />,
    );

    // 1. Open segment, switch to 精简版 & 月报原句, then click 取消 -> never calls onUpdateSegment
    fireEvent.click(screen.getByText(/收敛形成 8 类核心指标簇实施规格书并上线运行/));
    const fullBtn = screen.getByRole('button', { name: '完整版' });
    const conciseBtn = screen.getByRole('button', { name: '精简版' });
    const rawBtn = screen.getByRole('button', { name: '月报原句' });
    const textarea = screen.getByLabelText('直接修改文字') as HTMLTextAreaElement;

    expect(fullBtn.className).toContain('is-active');
    expect(conciseBtn.className).not.toContain('is-active');
    expect(rawBtn.className).not.toContain('is-active');

    fireEvent.click(conciseBtn);
    expect(textarea.value).toBe('建成 MDES 系统并完成 8 类指标簇规格书。');
    expect(conciseBtn.className).toContain('is-active');
    expect(fullBtn.className).not.toContain('is-active');
    expect(onUpdateSegment).not.toHaveBeenCalled();

    fireEvent.click(rawBtn);
    expect(textarea.value).toBe('5 月：医疗装备数据调研；9–10 月：医疗器械产业数据系统开发。');
    expect(rawBtn.className).toContain('is-active');
    expect(conciseBtn.className).not.toContain('is-active');
    expect(onUpdateSegment).not.toHaveBeenCalled();

    fireEvent.click(screen.getByRole('button', { name: '取消' }));
    expect(screen.queryByLabelText('直接修改文字')).toBeNull();
    expect(onUpdateSegment).not.toHaveBeenCalled();
    expect(screen.getByText(/收敛形成 8 类核心指标簇实施规格书并上线运行/)).toBeDefined();

    // 2. Switching version then closing via Escape or toggling header must also NOT call onUpdateSegment
    fireEvent.click(screen.getByText(/收敛形成 8 类核心指标簇实施规格书并上线运行/));
    fireEvent.click(screen.getByRole('button', { name: '精简版' }));
    fireEvent.keyDown(window, { key: 'Escape' });
    expect(screen.queryByLabelText('直接修改文字')).toBeNull();
    expect(onUpdateSegment).not.toHaveBeenCalled();

    fireEvent.click(screen.getByText(/收敛形成 8 类核心指标簇实施规格书并上线运行/));
    fireEvent.click(screen.getByRole('button', { name: '月报原句' }));
    fireEvent.click(screen.getByText(/收敛形成 8 类核心指标簇实施规格书并上线运行/));
    expect(screen.queryByLabelText('直接修改文字')).toBeNull();
    expect(onUpdateSegment).not.toHaveBeenCalled();

    // 3. Reopen, click 精简版, click 完成修改 -> commits { mode: 'concise' }
    fireEvent.click(screen.getByText(/收敛形成 8 类核心指标簇实施规格书并上线运行/));
    fireEvent.click(screen.getByRole('button', { name: '精简版' }));
    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(onUpdateSegment).toHaveBeenCalledTimes(1);
    expect(onUpdateSegment).toHaveBeenCalledWith('seg-mdes', { mode: 'concise' });
    expect(screen.queryByLabelText('直接修改文字')).toBeNull();

    // 4. Reopen, click 精简版, manually edit textarea, click 完成修改 -> commits { mode: 'custom', customText }
    onUpdateSegment.mockClear();
    fireEvent.click(screen.getByText(/收敛形成 8 类核心指标簇实施规格书并上线运行/));
    fireEvent.click(screen.getByRole('button', { name: '精简版' }));
    const editArea = screen.getByLabelText('直接修改文字') as HTMLTextAreaElement;
    fireEvent.change(editArea, { target: { value: '建成 MDES 系统并完成全部验收交付。' } });
    expect(screen.getByRole('button', { name: '完整版' }).className).not.toContain('is-active');
    expect(screen.getByRole('button', { name: '精简版' }).className).not.toContain('is-active');
    expect(screen.getByRole('button', { name: '月报原句' }).className).not.toContain('is-active');

    fireEvent.click(screen.getByRole('button', { name: '完成修改' }));
    expect(onUpdateSegment).toHaveBeenCalledTimes(1);
    expect(onUpdateSegment).toHaveBeenCalledWith('seg-mdes', {
      mode: 'custom',
      customText: '，建成 MDES 系统并完成全部验收交付。',
    });
  });

  it('resets all local inline editing drafts when switching partitions or employees (P1 #3)', () => {
    const ledgerA = makeMockLedger({
      employeeName: '陈实',
      year: 2026,
      jobTitle: '工程师',
      selfEvaluation: '陈实原有自我评价。',
      mdesInsertedText: '陈实原版 MDES 成果描述。',
    });
    const ledgerB = makeMockLedger({
      employeeName: '周明轩',
      year: 2026,
      jobTitle: '高级工程师',
      selfEvaluation: '周明轩原有自我评价。',
      mdesInsertedText: '周明轩原版 MDES 成果描述。',
    });
    const onUpdateSegment = vi.fn();
    const onUpdateDocField = vi.fn();
    const onChangeMeta = vi.fn();

    // Case 1: Segment draft leakage blocked when partitionKey + employee changes (same segmentId: 'seg-mdes')
    const { rerender } = render(
      <AssessmentWordView
        partitionKey="陈实::2026"
        ledger={ledgerA}
        onUpdateSegment={onUpdateSegment}
        onUpdateDocField={onUpdateDocField}
        onChangeMeta={onChangeMeta}
      />,
    );

    fireEvent.click(screen.getByText(/陈实原版 MDES 成果描述/));
    const segInputA = screen.getByLabelText('直接修改文字') as HTMLTextAreaElement;
    fireEvent.change(segInputA, { target: { value: '陈实未提交草稿' } });
    expect(segInputA.value).toBe('陈实未提交草稿');

    rerender(
      <AssessmentWordView
        partitionKey="周明轩::2026"
        ledger={ledgerB}
        onUpdateSegment={onUpdateSegment}
        onUpdateDocField={onUpdateDocField}
        onChangeMeta={onChangeMeta}
      />,
    );

    expect(screen.queryByLabelText('直接修改文字')).toBeNull();
    expect(screen.queryByDisplayValue('陈实未提交草稿')).toBeNull();
    expect(onUpdateSegment).not.toHaveBeenCalled();

    // Opening Person B's same segmentId loads Person B's text, never Person A's draft
    fireEvent.click(screen.getByText(/周明轩原版 MDES 成果描述/));
    expect((screen.getByLabelText('直接修改文字') as HTMLTextAreaElement).value).toBe(
      '周明轩原版 MDES 成果描述。',
    );
    fireEvent.click(screen.getByRole('button', { name: '取消' }));

    // Case 2: Free-text field (selfEvaluation) draft resets on workspace switch (even without explicit partitionKey)
    rerender(
      <AssessmentWordView
        ledger={ledgerA}
        onUpdateSegment={onUpdateSegment}
        onUpdateDocField={onUpdateDocField}
        onChangeMeta={onChangeMeta}
      />,
    );
    fireEvent.click(screen.getByText('陈实原有自我评价。'));
    const evalEditorA = screen.getByLabelText(/编辑：自我评价/) as HTMLTextAreaElement;
    fireEvent.change(evalEditorA, { target: { value: '陈实自评未提交草稿' } });
    expect(evalEditorA.value).toBe('陈实自评未提交草稿');

    rerender(
      <AssessmentWordView
        ledger={ledgerB}
        onUpdateSegment={onUpdateSegment}
        onUpdateDocField={onUpdateDocField}
        onChangeMeta={onChangeMeta}
      />,
    );
    expect(screen.queryByLabelText(/编辑：自我评价/)).toBeNull();
    expect(screen.queryByDisplayValue('陈实自评未提交草稿')).toBeNull();
    expect(onUpdateDocField).not.toHaveBeenCalled();

    // Case 3: Cover field (jobTitle) draft resets on workspace switch (e.g. switching year or person)
    fireEvent.click(screen.getByTitle('点击修改技术职务'));
    const coverInputB = screen.getByLabelText('修改封面技术职务') as HTMLInputElement;
    fireEvent.change(coverInputB, { target: { value: '周明轩临时职务草稿' } });
    expect(coverInputB.value).toBe('周明轩临时职务草稿');

    const ledgerB2025 = makeMockLedger({
      employeeName: '周明轩',
      year: 2025,
      jobTitle: '工程师',
    });
    rerender(
      <AssessmentWordView
        ledger={ledgerB2025}
        onUpdateSegment={onUpdateSegment}
        onUpdateDocField={onUpdateDocField}
        onChangeMeta={onChangeMeta}
      />,
    );
    expect(screen.queryByLabelText('修改封面技术职务')).toBeNull();
    expect(screen.queryByDisplayValue('周明轩临时职务草稿')).toBeNull();
    expect(onChangeMeta).not.toHaveBeenCalled();
  });

  it('idempotently integrates static bundle, worker module and portal card into a target ITEINav directory (AC-012)', () => {
    const tmpNav = fs.mkdtempSync(path.join(os.tmpdir(), 'mock-iteinav-'));
    const tmpDist = fs.mkdtempSync(path.join(os.tmpdir(), 'mock-dist-'));
    fs.mkdirSync(path.join(tmpNav, 'public'), { recursive: true });
    fs.mkdirSync(path.join(tmpNav, 'src'), { recursive: true });
    fs.writeFileSync(path.join(tmpDist, 'index.html'), '<html>annual</html>', 'utf8');

    const res1 = integrateIntoIteinav(tmpNav, { distDir: tmpDist });
    const res2 = integrateIntoIteinav(tmpNav, { distDir: tmpDist });

    expect(fs.existsSync(path.join(res2.staticTarget, 'index.html'))).toBe(true);
    expect(fs.existsSync(path.join(res2.moduleTarget, 'contract.ts'))).toBe(true);
    expect(fs.existsSync(path.join(res2.moduleTarget, 'mount.ts'))).toBe(true);
    expect(fs.existsSync(res1.registryPath)).toBe(true);

    const card = JSON.parse(fs.readFileSync(res1.registryPath, 'utf8'));
    expect(card.id).toBe('itei-annual');
    expect(card.href).toBe('/annual/');
  });
});
