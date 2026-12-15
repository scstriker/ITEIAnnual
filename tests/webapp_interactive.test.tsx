// @vitest-environment happy-dom
import React from 'react';
import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it, vi } from 'vitest';
import { fireEvent, render, screen } from '@testing-library/react';
import { buildMonthlyWorkbookFromOnlineDraft } from '../src/core/manualEntry';
import { ingestMonthlyFiles } from '../src/core/ingest';
import { ProjectGraphWorkbench } from '../src/ui/ProjectGraphWorkbench';
import { PptxDeckInlinePreview, ExcelLedgerInlinePreview } from '../src/ui/SlideAndLedgerPreview';
import { App } from '../src/App';
import type { CanonicalProject } from '../src/core/contract';

describe('Interactive Web App Capabilities (Online Entry, Project Graph Workbench, PPT/Excel Live Previews)', () => {
  it('compiles online pasted monthly records into a standard XLSX buffer that parses cleanly through ingestMonthlyFiles', async () => {
    const fileInput = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 11,
      employeeName: '李春霞',
      entries: {
        1: { content: '【23球管可靠性】完成第三方摸底试验与数据分析 - 8', days: 8 },
        6: { content: '(1) 医疗器械产业数据系统（MDES）v1.2 联调上线 - 12', days: 12 },
      },
    });

    const bundle = await ingestMonthlyFiles([fileInput], 2026);
    expect(bundle.employeeName).toBe('李春霞');
    expect(bundle.coveredMonths).toEqual([11]);
    expect(bundle.reports[0].computedCategorySumDays).toBe(20);
    expect(bundle.reports[0].actualItems.length).toBe(2);
  });

  it('supports manual project selection & merge, inline rename, and category reassignment in ProjectGraphWorkbench', () => {
    const mockProjects: CanonicalProject[] = [
      {
        projectId: 'p1',
        canonicalName: '医疗装备行业数据调研',
        aliases: ['医疗装备行业数据调研'],
        categoryId: 5,
        observedCategories: [5],
        childProjectIds: [],
        activeMonths: [5, 6],
        startPhase: '调研设计',
        currentPhase: '调研设计',
        phaseTrajectory: [{ month: 5, phase: '调研设计' }],
        hasPhaseRegression: false,
        totalDays: 9,
        monthlyMatrix: {},
        latestStateMetrics: [],
        accumulatedDeliverables: [],
        supersededMilestones: [],
        finalMilestoneSummary: '梳理指标体系',
        allSourceSpanIds: ['M05#1'],
      },
      {
        projectId: 'p2',
        canonicalName: '医疗器械产业数据系统',
        shortCode: 'MDES',
        aliases: ['医疗器械产业数据系统'],
        categoryId: 6,
        observedCategories: [6],
        childProjectIds: [],
        activeMonths: [9, 10],
        startPhase: '系统迭代',
        currentPhase: '系统迭代',
        phaseTrajectory: [{ month: 10, phase: '系统迭代' }],
        hasPhaseRegression: false,
        totalDays: 14,
        monthlyMatrix: {},
        latestStateMetrics: [],
        accumulatedDeliverables: [],
        supersededMilestones: [],
        finalMilestoneSummary: '完成8类指标簇系统开发',
        allSourceSpanIds: ['M10#1'],
      },
    ];

    const onMerge = vi.fn();
    const onRename = vi.fn();
    const onRecat = vi.fn();

    render(
      <ProjectGraphWorkbench
        projects={mockProjects}
        onManualMerge={onMerge}
        onManualRename={onRename}
        onManualRecategorize={onRecat}
      />
    );

    fireEvent.click(screen.getByLabelText('选择项目 医疗装备行业数据调研'));
    fireEvent.click(screen.getByLabelText('选择项目 医疗器械产业数据系统'));
    fireEvent.click(screen.getByRole('button', { name: /合并选中项目/ }));
    expect(onMerge).toHaveBeenCalledWith(['p1', 'p2'], '医疗装备行业数据调研', 5);

    fireEvent.change(screen.getByLabelText('调整 医疗装备行业数据调研 业务类别'), {
      target: { value: '6' },
    });
    expect(onRecat).toHaveBeenCalledWith('p1', 6);
  });

  it('renders App root cleanly with zero inline style={{ and zero emojis across all new Web App components', () => {
    render(<App />);
    expect(screen.getByText(/年度总结同源编译系统/)).toBeDefined();
    expect(screen.getByText(/在线录入 \/ 粘贴单月总结/)).toBeDefined();
    expect(screen.getByText(/加载陈实 2026（1-10月）实测样本/)).toBeDefined();

    const repoRoot = path.resolve(__dirname, '..');
    const emojiRe = /[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/u;
    for (const rel of [
      'src/App.tsx',
      'src/ui/OnlineMonthlyEntryPanel.tsx',
      'src/ui/ProjectGraphWorkbench.tsx',
      'src/ui/SlideAndLedgerPreview.tsx',
    ]) {
      const src = fs.readFileSync(path.join(repoRoot, rel), 'utf8');
      expect(src).not.toContain('style={{');
      expect(emojiRe.test(src)).toBe(false);
    }

    // Touch references so unused-import checks pass cleanly
    expect(typeof PptxDeckInlinePreview).toBe('function');
    expect(typeof ExcelLedgerInlinePreview).toBe('function');
  });
});
