// @vitest-environment happy-dom
import React from 'react';
import ExcelJS from 'exceljs';
import { describe, expect, it, vi, afterEach } from 'vitest';
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { ITEI_CATEGORIES, type ITEICategoryId } from '../src/core/contract';
import { buildMonthlyWorkbookFromOnlineDraft } from '../src/core/manualEntry';
import { ingestMonthlyFiles } from '../src/core/ingest';
import { loadBuiltinDemoMonthlyFiles } from '../src/core/demoDataset';
import { runAnnualSynthesisPipeline } from '../src/core/pipeline';
import { App } from '../src/App';

afterEach(() => {
  cleanup();
  vi.restoreAllMocks();
  try {
    window.sessionStorage.clear();
  } catch {
    // ignore storage cleanup errors
  }
});

async function makeCustomWorkbookFile(params: {
  filename: string;
  periodHeader: string;
  employeeName: string;
  entries: Partial<Record<ITEICategoryId, { content: string; days: number }>>;
}): Promise<File> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(params.employeeName || 'Sheet1');
  ws.getCell('A1').value = params.periodHeader;
  ws.getCell('A2').value = `姓名：${params.employeeName}`;
  ws.getCell('B2').value = '工作内容';
  ws.getCell('C2').value = '工作量';

  let sum = 0;
  for (const cat of ITEI_CATEGORIES) {
    const rowIdx = 2 + cat.id;
    const item = params.entries[cat.id];
    const days = item?.days ?? 0;
    sum += days;
    ws.getCell(`A${rowIdx}`).value = cat.id;
    ws.getCell(`B${rowIdx}`).value = item?.content
      ? `${cat.id}. ${cat.name}\n${item.content}`
      : `${cat.id}. ${cat.name}`;
    ws.getCell(`C${rowIdx}`).value = days;
  }
  ws.getCell('A11').value = '合计';
  ws.getCell('C11').value = { formula: 'SUM(C3:C10)', result: sum };

  const buf = await wb.xlsx.writeBuffer();
  return new File([new Uint8Array(buf as ArrayBuffer)], params.filename, {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

describe('Interactive Single-Page Workbench Flows', () => {
  it('compiles online pasted monthly records into a standard XLSX buffer that parses cleanly through ingestMonthlyFiles', async () => {
    const fileInput = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 11,
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成第三方摸底试验与数据分析 - 8', days: 8 },
        6: { content: '(1) 传感器可靠性数据平台（SRDP）v1.3 联调上线 - 12', days: 12 },
      },
    });

    const bundle = await ingestMonthlyFiles([fileInput], 2026);
    expect(bundle.employeeName).toBe('林远航');
    expect(bundle.coveredMonths).toEqual([11]);
    expect(bundle.reports[0].computedCategorySumDays).toBe(20);
    expect(bundle.reports[0].actualItems.length).toBe(2);
  });

  it('loads demo sample directly into single-page workbench, switches canvas & sidebar tabs, and toggles dark theme', async () => {
    render(<App />);

    expect(screen.getByText('一、导入月度工作总结')).toBeDefined();
    const demoBtn = screen.getByRole('button', { name: /载入示例数据/ });
    fireEvent.click(demoBtn);

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeDefined();
    });

    fireEvent.click(screen.getByRole('tab', { name: /Excel 台账/ }));
    fireEvent.click(screen.getByRole('tab', { name: /表 4/ }));
    expect(screen.queryByText('HOURS_CONFLICT')).toBeNull();
    expect(screen.queryByText('MISSING_MONTHS')).toBeNull();

    fireEvent.click(screen.getByRole('tab', { name: /述职 PPT/ }));
    fireEvent.click(screen.getByRole('button', { name: /下一页/ }));
    expect(screen.getAllByText(/一、年度总体概述与工作量分布/).length).toBeGreaterThanOrEqual(1);

    fireEvent.click(screen.getByRole('button', { name: /切换深色主题/ }));
    expect(document.documentElement.getAttribute('data-theme')).toBe('dark');
  });

  it('preserves months 1-10 when restoring a v2 (or v1) snapshot and appending Month 11 (PR-P1-1)', async () => {
    const demoFiles = await loadBuiltinDemoMonthlyFiles();
    const pipelineState = await runAnnualSynthesisPipeline({
      monthlyFiles: demoFiles,
    });

    const v2SnapshotJson = JSON.stringify({
      version: 2,
      ledger: pipelineState.ledger,
      bundle: pipelineState.bundle,
      baseDisambiguation: pipelineState.disambiguation,
      disambiguation: pipelineState.disambiguation,
      selectedOptions: {},
      userDisambigPatches: [],
    });

    render(<App />);

    const snapshotInput = screen.getByLabelText('选择进度快照 .json 文件');
    const snapFile = new File([v2SnapshotJson], '林远航_2026_工作台快照.json', {
      type: 'application/json',
    });
    fireEvent.change(snapshotInput, { target: { files: [snapFile] } });

    await waitFor(() => {
      expect(screen.getByText('10/12')).toBeTruthy();
      expect(screen.getByText('已载入文件（10 份）')).toBeTruthy();
    });

    const m11Draft = await buildMonthlyWorkbookFromOnlineDraft({
      year: 2026,
      month: 11,
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】完成年度结题验收资料归档 - 15', days: 15 },
      },
    });
    const m11File = new File([new Uint8Array(m11Draft.buffer)], m11Draft.filename, {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });

    const appendInput = screen.getByLabelText('追加导入月度考评表 .xlsx 文件');
    fireEvent.change(appendInput, { target: { files: [m11File] } });

    await waitFor(() => {
      expect(screen.getByText('11/12')).toBeTruthy();
      expect(screen.getByText('已载入文件（11 份）')).toBeTruthy();
    });

    // Also verify legacy v1 snapshot (where bundle is null/missing) synthesizes fallback seedReports and keeps 11 months
    const v1SnapshotJson = JSON.stringify({
      version: 1,
      ledger: pipelineState.ledger,
    });
    const sidebarSnapInput = screen.getByLabelText('恢复工作区快照 .json');
    fireEvent.change(sidebarSnapInput, {
      target: {
        files: [new File([v1SnapshotJson], 'legacy_v1.json', { type: 'application/json' })],
      },
    });
    await waitFor(() => {
      expect(screen.getByText('10/12')).toBeTruthy();
    });

    fireEvent.change(screen.getByLabelText('追加导入月度考评表 .xlsx 文件'), {
      target: { files: [m11File] },
    });
    await waitFor(() => {
      expect(screen.getByText('11/12')).toBeTruthy();
      expect(screen.getByText('已载入文件（11 份）')).toBeTruthy();
    });
  });

  it('deduplicates AFTER parsing workbook header month so two "7月..." named files with headers 7月 and 8月 both survive (PR-P1-2)', async () => {
    const file7 = await makeCustomWorkbookFile({
      filename: '7月考评表.xlsx',
      periodHeader: '2026年6月26日-2026年7月25日工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】7月高温老化测试 - 10', days: 10 },
      },
    });
    const file8Misnamed = await makeCustomWorkbookFile({
      filename: '7月考评表_副本.xlsx',
      periodHeader: '2026年7月26日-2026年8月25日工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】8月寿命模型拟合 - 12', days: 12 },
      },
    });

    render(<App />);

    const xlsxInput = screen.getByLabelText('选择月度考评表 .xlsx 文件');
    fireEvent.change(xlsxInput, { target: { files: [file7, file8Misnamed] } });

    await waitFor(() => {
      expect(screen.getByText('2/12')).toBeTruthy();
      expect(screen.getByText('已载入文件（2 份）')).toBeTruthy();
    });
    expect(screen.getByText(/核定 22 天/)).toBeTruthy();
  });

  it('automatically separates different employees into isolated workspaces with header switcher (Link-P0-02)', async () => {
    const fileAlice = await makeCustomWorkbookFile({
      filename: '2026年1月_林远航.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: {
        1: { content: '【24工业MEMS】传感器寿命测试 - 14', days: 14 },
      },
    });
    const fileBob = await makeCustomWorkbookFile({
      filename: '2026年1月_周明轩.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '周明轩',
      entries: {
        7: { content: '《工业总线协议一致性规范》起草 - 19', days: 19 },
      },
    });

    render(<App />);
    const xlsxInput = screen.getByLabelText('选择月度考评表 .xlsx 文件');
    fireEvent.change(xlsxInput, { target: { files: [fileAlice, fileBob] } });

    await waitFor(() => {
      expect(
        screen.getByText('检测到不同人员或年度的月报，已按姓名与年度自动分仓隔离。'),
      ).toBeTruthy();
    });

    const switcher = screen.getByLabelText('切换人员与年度工作区') as HTMLSelectElement;
    expect(switcher.options.length).toBe(2);
    // Active partition corresponds to the last incoming report (周明轩 · 2026 年度)
    expect(switcher.value).toBe('周明轩::2026');
    expect(screen.getByText(/周明轩 · 2026 年度 · 1 个月 · 核定 19 天/)).toBeTruthy();

    // Switch to 林远航 workspace and verify strict content isolation
    fireEvent.change(switcher, { target: { value: '林远航::2026' } });
    await waitFor(() => {
      expect(screen.getByText(/林远航 · 2026 年度 · 1 个月 · 核定 14 天/)).toBeTruthy();
    });
    const paper = screen.getByLabelText('仪综所年度考核表正文');
    expect(paper.textContent).not.toContain('工业总线协议一致性规范');
  });

  it('fully resets meta (employeeName, attachments) on workspace reset and blocks false toast on corrupt upload (Link-P0-03 & Link-P1-07)', async () => {
    render(<App />);

    // Corrupt .xlsx upload shows error alert and NO success status toast
    const landingXlsxInput = screen.getByLabelText('选择月度考评表 .xlsx 文件');
    const badFile = new File([new Uint8Array([1, 2, 3, 4, 5])], '损坏月报.xlsx', {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    fireEvent.change(landingXlsxInput, { target: { files: [badFile] } });

    await waitFor(() => {
      expect(screen.getByRole('alert')).toBeTruthy();
    });
    expect(screen.queryByText(/已载入 1 份月报/)).toBeNull();

    // Load a valid workbook for Employee A, attach an image, and customize jobTitle
    const fileA = await makeCustomWorkbookFile({
      filename: '2026年3月_林远航.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '林远航',
      entries: {
        6: { content: '传感器可靠性数据平台运维 - 16', days: 16 },
      },
    });
    fireEvent.change(landingXlsxInput, { target: { files: [fileA] } });

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });

    fireEvent.change(screen.getByLabelText(/技术职务/), {
      target: { value: '正高级工程师' },
    });
    const attachInput = screen.getByLabelText('上传考核表附图 PNG 或 JPG');
    const pngFile = new File([new Uint8Array([137, 80, 78, 71])], '架构图.png', {
      type: 'image/png',
    });
    fireEvent.change(attachInput, { target: { files: [pngFile] } });
    await waitFor(() => {
      expect(screen.getByLabelText('移除附件 架构图.png')).toBeTruthy();
    });

    // Reset workspace completely
    fireEvent.click(screen.getByRole('button', { name: /清空重来/ }));
    await waitFor(() => {
      expect(screen.getByText('一、导入月度工作总结')).toBeTruthy();
    });

    // Upload a nameless workbook: previous Employee A's name, jobTitle, and attachment must NOT leak
    const namelessFile = await makeCustomWorkbookFile({
      filename: '3月月报.xlsx',
      periodHeader: '2026年3月工作考评表',
      employeeName: '',
      entries: {
        6: { content: '实验室标准源例行巡检 - 10', days: 10 },
      },
    });
    fireEvent.change(screen.getByLabelText('选择月度考评表 .xlsx 文件'), {
      target: { files: [namelessFile] },
    });

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });
    expect(screen.queryByLabelText('移除附件 架构图.png')).toBeNull();
    expect((screen.getByLabelText(/技术职务/) as HTMLInputElement).value).toBe('工程师');
    expect((screen.getByLabelText(/姓名/) as HTMLInputElement).value).not.toBe('林远航');
  });

  it('preserves manual text edits in AssessmentWordView across subsequent sidebar jobTitle and arbitration updates (Link-P1-03)', async () => {
    render(<App />);
    fireEvent.click(screen.getByRole('button', { name: /载入示例数据/ }));

    await waitFor(() => {
      expect(screen.getByLabelText('仪综所年度考核表正文')).toBeTruthy();
    });

    // 1. Edit selfEvaluation inline on Word paper
    const customSelfEval = '本人手动审定后的年度自我评价定稿文本。';
    fireEvent.click(screen.getByTitle('点击编辑「自我评价」'));
    const fieldEditor = screen.getByLabelText(/编辑：自我评价/) as HTMLTextAreaElement;
    fireEvent.change(fieldEditor, { target: { value: customSelfEval } });
    fireEvent.click(screen.getByRole('button', { name: '完成' }));
    expect(screen.getByText(customSelfEval)).toBeTruthy();

    // 2. Edit active project segment custom text in side inspector
    const customSegSentence = '手动微调后的项目年度收官定稿表述。';
    const segTextarea = screen.getByLabelText(/直接修改文字/) as HTMLTextAreaElement;
    fireEvent.change(segTextarea, { target: { value: customSegSentence } });
    expect(
      screen.getByLabelText('仪综所年度考核表正文').textContent,
    ).toContain(customSegSentence);

    // 3. Change jobTitle in sidebar and switch arbitration option in 待核对 tab
    fireEvent.change(screen.getByLabelText(/技术职务/), {
      target: { value: '高级工程师' },
    });
    expect(screen.getByLabelText('仪综所年度考核表封面').textContent).toContain('高级工程师');

    fireEvent.click(screen.getByRole('tab', { name: /待核对/ }));
    const radios = screen.getAllByRole('radio') as HTMLInputElement[];
    const uncheckedRadio = radios.find((r) => !r.checked);
    if (uncheckedRadio) {
      fireEvent.click(uncheckedRadio);
    }

    // Both manual document field edit and manual segment override survive recomputation
    const paperText = screen.getByLabelText('仪综所年度考核表正文').textContent ?? '';
    expect(paperText).toContain(customSelfEval);
    expect(paperText).toContain(customSegSentence);
  });

  it('runs LLM disambiguate -> intermediate ledger recompute -> synthesize in order and isolates ITEINav session subject switches (Link-P1-01 & P1-08)', async () => {
    window.sessionStorage.setItem('itei-annual-active-subject', 'user-a@itei.cn');
    let currentViewerSubject = 'user-a@itei.cn';
    let capturedSynthesizeBody: Record<string, unknown> | null = null;
    let shouldFailSynthesize = true;

    vi.spyOn(globalThis, 'fetch').mockImplementation(async (input, init) => {
      const url = typeof input === 'string' ? input : input.toString();
      if (url.includes('/api/annual/health')) {
        return new Response(
          JSON.stringify({
            ok: true,
            llmConfigured: true,
            activeProvider: 'gemini',
            viewer: {
              authenticated: true,
              subject: currentViewerSubject,
              name: currentViewerSubject === 'user-a@itei.cn' ? '林远航' : '周明轩',
              email: currentViewerSubject,
            },
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/disambiguate')) {
        const reqJson = JSON.parse(String(init?.body ?? '{}')) as {
          clusters: Array<{ projectId: string; primaryCategoryId: ITEICategoryId }>;
        };
        const firstTwo = reqJson.clusters.slice(0, 2);
        return new Response(
          JSON.stringify({
            merges:
              firstTwo.length === 2
                ? [
                    {
                      sourceProjectIds: [firstTwo[0].projectId, firstTwo[1].projectId],
                      targetCanonicalName: '大模型归并后智能传感平台',
                      primaryCategoryId: firstTwo[0].primaryCategoryId,
                      rationale: '跨月同源研发任务归并',
                    },
                  ]
                : [],
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      if (url.includes('/api/annual/synthesize')) {
        capturedSynthesizeBody = JSON.parse(String(init?.body ?? '{}')) as Record<string, unknown>;
        if (shouldFailSynthesize) {
          return new Response(
            JSON.stringify({ error: { message: '今日配额已用尽' } }),
            { status: 429, headers: { 'Content-Type': 'application/json' } },
          );
        }
        return new Response(
          JSON.stringify({
            selfEvaluation: '经大模型润色后的年度自我评价。',
          }),
          { status: 200, headers: { 'Content-Type': 'application/json' } },
        );
      }
      return new Response('Not Found', { status: 404 });
    });

    render(<App />);

    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('林远航');
    });

    const f1 = await makeCustomWorkbookFile({
      filename: '2026年1月.xlsx',
      periodHeader: '2026年1月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '传感数据台账原型设计 - 8', days: 8 } },
    });
    const f2 = await makeCustomWorkbookFile({
      filename: '2026年5月.xlsx',
      periodHeader: '2026年5月工作考评表',
      employeeName: '林远航',
      entries: { 6: { content: '智能监控门户权限联调 - 10', days: 10 } },
    });
    fireEvent.change(screen.getByLabelText('选择月度考评表 .xlsx 文件'), {
      target: { files: [f1, f2] },
    });

    await waitFor(() => {
      expect(screen.getByRole('button', { name: /智能润色/ })).toBeTruthy();
    });

    // First attempt: /synthesize returns 429 -> must surface server error and NOT show completion toast
    fireEvent.click(screen.getByRole('button', { name: /智能润色/ }));
    await waitFor(() => {
      expect(screen.getByRole('alert').textContent).toContain('今日配额已用尽');
    });
    expect(screen.queryByText('智能润色已完成并同步更新成稿。')).toBeNull();

    // Verify /synthesize already received the post-disambiguation merged project name in intermediate ledger!
    const synJsonStr = JSON.stringify(capturedSynthesizeBody ?? {});
    expect(synJsonStr).toContain('大模型归并后智能传感平台');

    // Second attempt succeeds
    shouldFailSynthesize = false;
    fireEvent.click(screen.getByRole('button', { name: /智能润色/ }));
    await waitFor(() => {
      expect(screen.getByText('智能润色已完成并同步更新成稿。')).toBeTruthy();
    });
    expect(screen.getByLabelText('仪综所年度考核表正文').textContent).toContain(
      '经大模型润色后的年度自我评价。',
    );

    // Simulate ITEINav account switch in another tab followed by visibilitychange -> clears User A workspace
    currentViewerSubject = 'user-b@itei.cn';
    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      get: () => 'visible',
    });
    fireEvent(document, new Event('visibilitychange'));

    await waitFor(() => {
      expect(screen.getByLabelText('当前已登录账号').textContent).toBe('周明轩');
      expect(screen.getByText('一、导入月度工作总结')).toBeTruthy();
    });
  });
});
