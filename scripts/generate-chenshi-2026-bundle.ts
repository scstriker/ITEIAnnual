import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { runAnnualSynthesisPipeline } from '../src/core/pipeline';
import { exportAnnualXlsx } from '../src/exporters/xlsxExporter';
import { exportAnnualDocx } from '../src/exporters/docxExporter';
import { exportAnnualPptx } from '../src/exporters/pptxExporter';
import { ITEI_CATEGORIES } from '../src/core/contract';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..');

export async function generateChenshiRealSample(outDir?: string) {
  const fixturesDir = path.join(repoRoot, 'tests', 'fixtures');
  const targetDir = outDir || path.join(repoRoot, 'output-samples');
  fs.mkdirSync(targetDir, { recursive: true });

  const monthlyNames = [
    'monthly_01.xlsx',
    'monthly_02.xlsx',
    'monthly_03.xlsx',
    'monthly_04.xlsx',
    'monthly_05.xlsx',
    'monthly_06.xlsx',
    'monthly_07.xlsx',
    'monthly_08.xlsx',
    'monthly_09.xlsx',
    'monthly_10.xlsx',
  ];

  const monthlyFiles = monthlyNames.map((fn) => ({
    filename: fn,
    buffer: new Uint8Array(fs.readFileSync(path.join(fixturesDir, fn))),
  }));

  const priorDocxBuffer = new Uint8Array(
    fs.readFileSync(path.join(fixturesDir, 'chenshi_2025_annual.docx'))
  );

  const state = await runAnnualSynthesisPipeline({
    monthlyFiles,
    priorDocxBuffer,
    metaOverrides: {
      year: 2026,
    },
  });

  const [xlsxBytes, cleanDocxBytes, trackDocxBytes, pptxBytes] = await Promise.all([
    exportAnnualXlsx(state.ledger),
    exportAnnualDocx(state.ledger, { trackChangesMode: false }),
    exportAnnualDocx(state.ledger, { trackChangesMode: true }),
    exportAnnualPptx(state.ledger),
  ]);

  const paths = {
    xlsx: path.join(targetDir, '年度总结.xlsx'),
    cleanDocx: path.join(targetDir, '陈实2026年度年终总结_正式清稿.docx'),
    trackDocx: path.join(targetDir, '陈实2026年度年终总结_修订溯源版.docx'),
    pptx: path.join(targetDir, '陈实2026年度述职报告.pptx'),
  };

  fs.writeFileSync(paths.xlsx, xlsxBytes);
  fs.writeFileSync(paths.cleanDocx, cleanDocxBytes);
  fs.writeFileSync(paths.trackDocx, trackDocxBytes);
  fs.writeFileSync(paths.pptx, pptxBytes);

  return { state, paths, sizes: {
    xlsx: xlsxBytes.byteLength,
    cleanDocx: cleanDocxBytes.byteLength,
    trackDocx: trackDocxBytes.byteLength,
    pptx: pptxBytes.byteLength,
  }};
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  generateChenshiRealSample().then(({ state, paths, sizes }) => {
    const { ledger } = state;
    console.log('=== 陈实 2026 (1-10月实测数据) 同源合成审计摘要 ===');
    console.log(`考核人: ${ledger.meta.employeeName} | 部门: ${ledger.meta.department} | 职务: ${ledger.meta.jobTitle}`);
    console.log(`覆盖月份: ${ledger.coveredMonths.join(', ')} (缺失: ${ledger.missingMonths.join(', ')})`);
    console.log(`核定全年总工作量: ${ledger.totalAnnualDays} 天`);
    console.log(`消歧归并后规范项目实体数: ${ledger.projects.length} 项 | 待确认仲裁条数: ${ledger.arbitrations.length} 条`);
    for (const c of ITEI_CATEGORIES) {
      const cl = ledger.categories[c.id];
      console.log(`  ${c.fullLabel}: 账面 ${cl.reportedDaysSum}天 -> 核定 ${cl.reconciledDays}天 (${cl.projects.length}项)`);
    }
    console.log('输出产物:', paths, sizes);
  });
}
