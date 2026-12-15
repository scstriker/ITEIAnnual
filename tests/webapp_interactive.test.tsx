// @vitest-environment happy-dom
import React from 'react';
import { describe, expect, it, afterEach } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { buildMonthlyWorkbookFromOnlineDraft } from '../src/core/manualEntry';
import { ingestMonthlyFiles } from '../src/core/ingest';
import { App } from '../src/App';

afterEach(() => {
  cleanup();
});

describe('Interactive Single-Page Workbench Flows', () => {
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

  it('loads demo sample directly into single-page workbench, switches canvas & sidebar tabs, and toggles dark theme', async () => {
    render(<App />);

    // 空态首屏
    expect(screen.getByText('一、导入月度工作总结')).toBeDefined();
    const demoBtn = screen.getByRole('button', { name: /载入示例数据/ });
    fireEvent.click(demoBtn);

    // 载入后直达单页工作台（左侧资料/待核对/项目 + 右侧统一 Word 考核表）
    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeDefined();
    });

    // 切换右侧至 Excel 台账并核验 Sheet 4 无英文枚举泄露
    fireEvent.click(screen.getByRole('tab', { name: /Excel 台账/ }));
    fireEvent.click(screen.getByRole('tab', { name: /表 4/ }));
    expect(screen.queryByText('HOURS_CONFLICT')).toBeNull();
    expect(screen.queryByText('MISSING_MONTHS')).toBeNull();

    // 切换右侧至 述职 PPT 并翻页核验第 2 页要点渲染
    fireEvent.click(screen.getByRole('tab', { name: /述职 PPT/ }));
    fireEvent.click(screen.getByRole('button', { name: /下一页/ }));
    expect(screen.getAllByText(/一、年度总体概述与工作量分布/).length).toBeGreaterThanOrEqual(1);

    // 切换深色主题
    fireEvent.click(screen.getByRole('button', { name: /切换深色主题/ }));
    expect(document.documentElement.getAttribute('data-theme')).toBe('dark');
  });
});
