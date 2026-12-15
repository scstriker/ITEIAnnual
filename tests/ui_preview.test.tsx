// @vitest-environment happy-dom
import React from 'react';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { describe, expect, it, vi } from 'vitest';
import { fireEvent, render, screen } from '@testing-library/react';
import { ExportToolbar } from '../src/ui/ExportToolbar';
import { StepRevisionPreview } from '../src/ui/StepRevisionPreview';
import type { CanonicalAnnualLedger, ITEICategoryId, CategoryLedger, RevisionSegment } from '../src/core/contract';
import { ITEI_CATEGORIES } from '../src/core/contract';
// @ts-expect-error mjs integration script
import { integrateIntoIteinav } from '../scripts/integrate-into-iteinav.mjs';

function makeMockLedger(): CanonicalAnnualLedger {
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
    deletedEarlyText: '早期阶段（5-6月）：开展医疗装备数据调研，梳理227项基础指标',
    insertedFinalText: '建成医疗器械产业数据系统（MDES），收敛形成8类核心指标簇实施规格书并上线运行。',
    conciseFinalText: '建成MDES系统并完成8类指标簇规格书。',
    rawConcatFallbackText: '5月：医疗装备数据调研；9-10月：医疗器械产业数据系统/MDES开发。',
    mode: 'pending',
    provenance: [
      { spanId: 'M05#actual.cat6.i0', month: 5, cellRef: 'B8', originalCategoryId: 6, quote: '医疗装备数据调研 - 5' },
      { spanId: 'M06#actual.cat5.i0', month: 6, cellRef: 'B7', originalCategoryId: 5, quote: '医疗装备行业数据调研 - 4' },
      { spanId: 'M10#actual.cat6.i2', month: 10, cellRef: 'B8', originalCategoryId: 6, quote: '医疗器械产业数据系统/MDES - 6' },
    ],
    aliasesMerged: ['医疗装备数据调研', '医疗装备行业数据调研', '医疗器械产业数据系统/MDES'],
    phaseBadge: '调研设计(5月) → 系统迭代(10月)',
    rationale: '跨月更名且在6月曾游移至政府支撑类，按最新主归属归并至实验室和平台运维，以10月终态覆盖早期227项调研中间态。',
  };

  categorySegments[6] = [segMdes];

  return {
    meta: {
      year: 2026,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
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
        monthlyMatrix: {
          5: { month: 5, active: true, phase: '调研设计', allocatedDays: 5, summaryText: '227项指标调研', sourceSpanIds: ['M05#actual.cat6.i0'], originalCategoryId: 6 },
          6: { month: 6, active: true, phase: '调研设计', allocatedDays: 4, summaryText: '行业数据调研', sourceSpanIds: ['M06#actual.cat5.i0'], originalCategoryId: 5 },
          10: { month: 10, active: true, phase: '系统迭代', allocatedDays: 6, summaryText: 'MDES系统与8类指标簇', sourceSpanIds: ['M10#actual.cat6.i2'], originalCategoryId: 6 },
        },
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
      coverYear: 2026,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      goalsOverview: '一是推进高端仪器纵向科研；二是深化医疗装备产业支撑与数字化平台建设。',
      categoryGoals,
      reportOverviewIntro: '围绕医疗装备科研攻关与数字化平台主线开展工作，1-10月累计工作量 155 天。',
      reportOverviewPillars: '全年重点完成：1）纵向项目推进；2）MDES数据系统建设。',
      flagshipSupportAchievements: '（1）支撑类：支撑装备工业司行业数据体系梳理。',
      flagshipTechAchievements: '（2）技术类：建成医疗器械产业数据系统（MDES）。',
      categoryExecutionIntro: { 6: '围绕中心科研工具链与产业数据库持续建设：' },
      categorySegments,
      selfEvaluation: '工作扎实严谨，注重工具链沉淀。',
      effortDirections: '一是补齐11-12月收官验收；二是深化平台化推广。',
      suggestions: '建议持续推进中心共性科研软件底座统一化。',
      lintFixesApplied: [],
    },
  };
}

describe('StepRevisionPreview & ExportToolbar (AC-011 & AC-012)', () => {
  it('renders A4 assessment form with Word redline del/ins, keeps 0-day categories empty without "无", and operates revision rail', () => {
    const ledger = makeMockLedger();
    const onUpdateSegment = vi.fn();
    const onUpdateDocField = vi.fn();
    const onAcceptAllRevisions = vi.fn();

    render(
      <StepRevisionPreview
        ledger={ledger}
        onUpdateSegment={onUpdateSegment}
        onUpdateDocField={onUpdateDocField}
        onAcceptAllRevisions={onAcceptAllRevisions}
        onBack={() => {}}
        toolbarSlot={
          <ExportToolbar
            ledger={ledger}
            onExportXlsx={async () => {}}
            onExportCleanDocx={async () => {}}
            onExportTrackChangesDocx={async () => {}}
            onExportPptx={async () => {}}
            onExportAllZip={async () => {}}
            busyTarget={null}
          />
        }
      />
    );

    // 封面与表头
    expect(screen.getByText(/仪综所2026年度/)).toBeDefined();
    expect(screen.getByText('考核表')).toBeDefined();
    expect(screen.getByText(/（6）实验室和平台运维（110天）/)).toBeDefined();
    // 0 天空类别仅渲染标题，不标（0天），不写“无”
    expect(screen.getAllByText('（2）纵向项目申报').length).toBeGreaterThanOrEqual(1);
    expect(screen.queryByText(/纵向项目申报（0天）/)).toBeNull();

    // 默认修订溯源视图含 <del> 与 <ins>
    expect(screen.getByText(/梳理227项基础指标/)).toBeDefined();
    const insNodes = screen.getAllByText(/收敛形成8类核心指标簇实施规格书/);
    expect(insNodes.length).toBeGreaterThanOrEqual(1);
    expect(insNodes[0].tagName.toLowerCase()).toBe('ins');

    // 点击段落聚焦右侧批注溯源轨
    fireEvent.click(insNodes[0]);
    expect(screen.getByText(/5月 B8/)).toBeDefined();
    expect(screen.getByText(/6月 B7/)).toBeDefined();
    expect(screen.getAllByText(/调研设计\(5月\) → 系统迭代\(10月\)/).length).toBeGreaterThanOrEqual(1);

    // 切换精简版与回退原句
    fireEvent.click(screen.getByRole('button', { name: /采用精简表述/ }));
    expect(onUpdateSegment).toHaveBeenCalledWith('seg-mdes', { mode: 'concise' });

    fireEvent.click(screen.getByRole('button', { name: /回退月报拼接/ }));
    expect(onUpdateSegment).toHaveBeenCalledWith('seg-mdes', { mode: 'reverted' });

    // 切换到正式清稿视图隐藏删除线旧进度
    fireEvent.click(screen.getByRole('button', { name: /正式清稿视图/ }));
    expect(screen.queryByText(/梳理227项基础指标/)).toBeNull();
  });

  it('triggers all 5 export actions from ExportToolbar and enforces zero inline style={{ and zero emojis', async () => {
    const ledger = makeMockLedger();
    const fnXlsx = vi.fn(async () => {});
    const fnClean = vi.fn(async () => {});
    const fnTrack = vi.fn(async () => {});
    const fnPptx = vi.fn(async () => {});
    const fnZip = vi.fn(async () => {});

    render(
      <ExportToolbar
        ledger={ledger}
        onExportXlsx={fnXlsx}
        onExportCleanDocx={fnClean}
        onExportTrackChangesDocx={fnTrack}
        onExportPptx={fnPptx}
        onExportAllZip={fnZip}
        busyTarget={null}
      />
    );

    fireEvent.click(screen.getByRole('button', { name: /年度总结\.xlsx/ }));
    fireEvent.click(screen.getByRole('button', { name: /正式清稿\.docx/ }));
    fireEvent.click(screen.getByRole('button', { name: /修订溯源版\.docx/ }));
    fireEvent.click(screen.getByRole('button', { name: /述职报告\.pptx/ }));
    fireEvent.click(screen.getByRole('button', { name: /打包四件套\.zip/ }));

    expect(fnXlsx).toHaveBeenCalledTimes(1);
    expect(fnClean).toHaveBeenCalledTimes(1);
    expect(fnTrack).toHaveBeenCalledTimes(1);
    expect(fnPptx).toHaveBeenCalledTimes(1);
    expect(fnZip).toHaveBeenCalledTimes(1);

    // 扫描源码确保 0 内联 style={{ 且 0 Emoji（严格满足 nav.sensor-cloud.org CSP 与 ITEI 视觉规范）
    const repoRoot = path.resolve(__dirname, '..');
    const emojiRe = /[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/u;
    for (const rel of ['src/ui/ExportToolbar.tsx', 'src/ui/StepRevisionPreview.tsx']) {
      const code = fs.readFileSync(path.join(repoRoot, rel), 'utf8');
      expect(code).not.toContain('style={{');
      expect(emojiRe.test(code)).toBe(false);
    }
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
