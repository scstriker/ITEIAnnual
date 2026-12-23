import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { Window } from 'happy-dom';
import { execFileSync, spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import {
  DEFAULT_NEXT_YEAR_MOTTO,
  ITEI_CATEGORIES,
  type AttachmentImage,
  type CanonicalAnnualLedger,
  type CategoryLedger,
  type FinalizedCategoryBlock,
  type FinalizedDocument,
  type ITEICategoryId,
  type RevisionSegment,
  type SlideDeckCompiled,
} from '../src/core/contract';
import { exportAnnualDocx, exportFinalizedDocx } from '../src/exporters/docxExporter';
import { exportDeliverableBundleZip } from '../src/exporters/zipExporter';

const domWindow = new Window();

function parseXmlDocument(xml: string) {
  const parser = new domWindow.DOMParser();
  return parser.parseFromString(xml, 'application/xml');
}

function isTag(el: { tagName: string }, expected: string): boolean {
  return el.tagName.toLowerCase() === expected.toLowerCase();
}

/**
 * Generates a valid minimal 160x90 RGB PNG binary (pure deterministic bytes, valid CRC/zlib)
 * so LibreOffice decodes and renders the embedded PNG cleanly during PDF export.
 */
function createValidPngBytes(): Uint8Array {
  const width = 160;
  const height = 90;

  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    crcTable[n] = c >>> 0;
  }
  const crc32 = (buf: Uint8Array): number => {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) {
      c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  };
  const adler32 = (buf: Uint8Array): number => {
    let a = 1;
    let b = 0;
    for (let i = 0; i < buf.length; i++) {
      a = (a + buf[i]) % 65521;
      b = (b + a) % 65521;
    }
    return ((b << 16) | a) >>> 0;
  };
  const u32be = (val: number): number[] => [
    (val >>> 24) & 0xff,
    (val >>> 16) & 0xff,
    (val >>> 8) & 0xff,
    val & 0xff,
  ];
  const makeChunk = (type: string, data: Uint8Array): Uint8Array => {
    const typeBytes = new Uint8Array([
      type.charCodeAt(0),
      type.charCodeAt(1),
      type.charCodeAt(2),
      type.charCodeAt(3),
    ]);
    const crcInput = new Uint8Array(4 + data.length);
    crcInput.set(typeBytes, 0);
    crcInput.set(data, 4);
    const crc = crc32(crcInput);
    const out = new Uint8Array(8 + data.length + 4);
    out.set(u32be(data.length), 0);
    out.set(typeBytes, 4);
    out.set(data, 8);
    out.set(u32be(crc), 8 + data.length);
    return out;
  };

  const ihdr = new Uint8Array([...u32be(width), ...u32be(height), 8, 2, 0, 0, 0]);

  const rowLen = 1 + width * 3;
  const raw = new Uint8Array(height * rowLen);
  for (let y = 0; y < height; y++) {
    const rowOffset = y * rowLen;
    raw[rowOffset] = 0;
    for (let x = 0; x < width; x++) {
      const px = rowOffset + 1 + x * 3;
      raw[px] = 0x04;
      raw[px + 1] = 0x44;
      raw[px + 2] = 0x70;
    }
  }

  const blocks: number[] = [0x78, 0x01];
  let offset = 0;
  while (offset < raw.length) {
    const len = Math.min(32768, raw.length - offset);
    const isLast = offset + len >= raw.length ? 1 : 0;
    const nlen = ~len & 0xffff;
    blocks.push(isLast, len & 0xff, (len >>> 8) & 0xff, nlen & 0xff, (nlen >>> 8) & 0xff);
    for (let i = 0; i < len; i++) {
      blocks.push(raw[offset + i]);
    }
    offset += len;
  }
  blocks.push(...u32be(adler32(raw)));

  const sig = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const cIhdr = makeChunk('IHDR', ihdr);
  const cIdat = makeChunk('IDAT', new Uint8Array(blocks));
  const cIend = makeChunk('IEND', new Uint8Array(0));

  const out = new Uint8Array(sig.length + cIhdr.length + cIdat.length + cIend.length);
  let pos = 0;
  for (const part of [sig, cIhdr, cIdat, cIend]) {
    out.set(part, pos);
    pos += part.length;
  }
  return out;
}

/**
 * Valid minimal 2x1 baseline JPEG binary (SOI + APP0 + DQT + SOF0 + DHT + SOS + EOI).
 */
function createValidJpegBytes(): Uint8Array {
  return Uint8Array.from([
    0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46, 0x49, 0x46, 0x00, 0x01, 0x01, 0x01, 0x00, 0x48,
    0x00, 0x48, 0x00, 0x00, 0xff, 0xdb, 0x00, 0x43, 0x00, 0x03, 0x02, 0x02, 0x03, 0x02, 0x02, 0x03,
    0x03, 0x03, 0x03, 0x04, 0x03, 0x03, 0x04, 0x05, 0x08, 0x05, 0x05, 0x04, 0x04, 0x05, 0x0a, 0x07,
    0x07, 0x06, 0x08, 0x0c, 0x0a, 0x0c, 0x0c, 0x0b, 0x0a, 0x0b, 0x0b, 0x0d, 0x0e, 0x12, 0x10, 0x0d,
    0x0e, 0x11, 0x0e, 0x0b, 0x0b, 0x10, 0x16, 0x10, 0x11, 0x13, 0x14, 0x15, 0x15, 0x15, 0x0c, 0x0f,
    0x17, 0x18, 0x16, 0x14, 0x18, 0x12, 0x14, 0x15, 0x14, 0xff, 0xc0, 0x00, 0x0b, 0x08, 0x00, 0x01,
    0x00, 0x02, 0x01, 0x01, 0x11, 0x00, 0xff, 0xc4, 0x00, 0x14, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x09, 0xff, 0xc4, 0x00, 0x14,
    0x10, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0x00, 0x00, 0xff, 0xda, 0x00, 0x08, 0x01, 0x01, 0x00, 0x00, 0x3f, 0x00, 0xd2, 0xcf, 0x20, 0xff,
    0xd9,
  ]);
}

function buildSampleLedger(options?: {
  withAttachments?: boolean;
  withXmlEdgeChars?: boolean;
}): CanonicalAnnualLedger {
  const daysByCat: Record<ITEICategoryId, number> = {
    1: 71,
    2: 0, // 0-day category -> MUST render bold header with NO （0天） and NO "无"
    3: 25,
    4: 0, // 0-day category -> MUST render bold header with NO （0天） and NO "无"
    5: 28,
    6: 114.5,
    7: 5,
    8: 15,
  };

  const categories = {} as Record<ITEICategoryId, CategoryLedger>;
  for (const cat of ITEI_CATEGORIES) {
    const d = daysByCat[cat.id];
    categories[cat.id] = {
      categoryId: cat.id,
      categoryName: cat.name,
      fullLabel: cat.fullLabel,
      reportedDaysSum: d,
      itemizedDaysSum: d,
      reconciledDays: d,
      projects: [],
      nonProjectDaysAdjustment: 0,
    };
  }

  const totalAnnualDays = Object.values(daysByCat).reduce((acc, v) => acc + v, 0);

  const edgeSuffix = options?.withXmlEdgeChars
    ? '（含特殊符号 A&B <C> "D" \'E\' 及非法控制符\x00\x07\x0B\x1F清洗验证）'
    : '';

  const segCat1A: RevisionSegment = {
    segmentId: 'seg-cat1-22us',
    projectId: 'proj-22us',
    categoryId: 1,
    titlePrefix: '【22超声】',
    deletedEarlyText: '3月推进结题材料初稿与预验收准备；',
    insertedFinalText: `完成结题报告编制，申请发明专利1项，配合牵头单位通过项目验收${edgeSuffix}。`,
    conciseFinalText: '申请专利1项，配合牵头单位完成项目验收。',
    rawConcatFallbackText: '[3月] 结题材料初稿；[9月] 配合验收。',
    mode: 'accepted',
    provenance: [
      {
        spanId: 'M03#actual.cat1.i0',
        month: 3,
        cellRef: 'B3',
        originalCategoryId: 1,
        quote: '【22超声】推进结题材料初稿 - 8',
      },
      {
        spanId: 'M09#actual.cat1.i0',
        month: 9,
        cellRef: 'B3',
        originalCategoryId: 1,
        quote: '【22超声】申请专利1项并配合项目验收 - 12',
      },
    ],
    aliasesMerged: ['22超声', '超声换能器课题'],
    phaseBadge: '测试验证(3月) → 验收交付(9月)',
    rationale: '按课题代号【22超声】跨月归并，年末验收终态覆盖3月中间准备态。',
  };

  const segCat1B: RevisionSegment = {
    segmentId: 'seg-cat1-23tube',
    projectId: 'proj-23tube',
    categoryId: 1,
    titlePrefix: '【23球管可靠性】',
    insertedFinalText: '完成球管寿命加速退化数据分析、可靠性评估程序编码与中期验收。',
    conciseFinalText: '完成中期验收。',
    rawConcatFallbackText: '[6月] 中期材料与程序编码。',
    mode: 'concise',
    provenance: [
      {
        spanId: 'M06#actual.cat1.i1',
        month: 6,
        cellRef: 'B3',
        originalCategoryId: 1,
        quote: '【23球管可靠性】中期验收与数据分析 - 15',
      },
    ],
    aliasesMerged: ['23球管可靠性'],
    phaseBadge: '系统迭代(4月) → 测试验证(6月)',
    rationale: '用户切换为精简版表述。',
  };

  const segCat3: RevisionSegment = {
    segmentId: 'seg-cat3-pcct',
    projectId: 'proj-pcct',
    categoryId: 3,
    titlePrefix: '[光子CT（PCCT）专题报告]：',
    deletedEarlyText: '抽取参考大纲结构并建立三级标题初稿；',
    insertedFinalText: '完成研究方案制定、关键技术数据逐条核验及多轮修订，按期高质量交付。',
    conciseFinalText: '按期交付《光子CT（PCCT）专题报告》。',
    rawConcatFallbackText: '[4月] 大纲抽取；[8月] 交付报告。',
    mode: 'pending',
    provenance: [
      {
        spanId: 'M04#actual.cat3.i0',
        month: 4,
        cellRef: 'B5',
        originalCategoryId: 3,
        quote: '光子CT专题报告大纲抽取 - 10',
      },
      {
        spanId: 'M08#actual.cat3.i0',
        month: 8,
        cellRef: 'B5',
        originalCategoryId: 3,
        quote: '光子CT（PCCT）专题报告核验交付 - 15',
      },
    ],
    aliasesMerged: ['光子CT报告', '光子CT（PCCT）专题报告'],
    phaseBadge: '调研设计(4月) → 验收交付(8月)',
    rationale: '横向咨询项目方法论闭环归并。',
  };

  const segCat5: RevisionSegment = {
    segmentId: 'seg-cat5-gov',
    projectId: 'proj-gov',
    categoryId: 5,
    titlePrefix: '',
    insertedFinalText:
      '全年支撑内容主要包括：配合完善医疗装备重大专项动议材料；完成公共服务平台运行情况与绩效报告；完成显微镜产业链图谱5张。',
    conciseFinalText: '完成重大专项动议、平台绩效报告与产业链图谱支撑。',
    rawConcatFallbackText: '政府支撑原始拼接。',
    mode: 'custom',
    customText:
      '全年支撑内容主要包括：配合完善医疗装备重大专项动议相关材料；完成公共服务平台三年运行情况报告与5张显微镜产业链图谱。',
    provenance: [
      {
        spanId: 'M05#actual.cat5.i0',
        month: 5,
        cellRef: 'B7',
        originalCategoryId: 5,
        quote: '医疗装备重大专项动议支撑 - 14',
      },
    ],
    aliasesMerged: ['重大专项动议支撑'],
    phaseBadge: '持续运维(5月)',
    rationale: '采用用户自定义微调文本。',
  };

  const segCat6: RevisionSegment = {
    segmentId: 'seg-cat6-mdes',
    projectId: 'proj-mdes',
    categoryId: 6,
    titlePrefix: '【医疗器械产业数据系统/MDES】',
    deletedEarlyText: '5月完成医疗装备数据调研并梳理227项核心指标；6月完成注册数据字段映射；',
    insertedFinalText:
      '建成医疗器械产业数据系统（MDES），覆盖1200项核心指标与6本传感器专业期刊，累计入库285份国家标准并贯通RAG问答工具链。',
    conciseFinalText: '建成MDES系统并入库285份国家标准。',
    rawConcatFallbackText: '[5月] 梳理227项指标；[10月] 建成MDES系统。',
    mode: 'pending',
    provenance: [
      {
        spanId: 'M05#actual.cat6.i0',
        month: 5,
        cellRef: 'B8',
        originalCategoryId: 6,
        quote: '医疗装备数据调研，梳理227项指标 - 10',
      },
      {
        spanId: 'M06#actual.cat5.i1',
        month: 6,
        cellRef: 'B7',
        originalCategoryId: 5,
        quote: '行业注册数据调研映射 - 8',
      },
      {
        spanId: 'M10#actual.cat6.i0',
        month: 10,
        cellRef: 'B8',
        originalCategoryId: 6,
        quote: '医疗器械产业数据系统/MDES上线，覆盖1200项指标 - 22',
      },
    ],
    aliasesMerged: ['医疗装备数据调研', '行业数据调研', '注册数据调研', '医疗器械产业数据系统/MDES'],
    phaseBadge: '调研设计(5月) → 原型研发(6月) → 系统迭代(10月)',
    rationale: 'LATEST_WINS：10月1200项终态指标覆盖5月227项中间进度；跨类别游移归口至实验室和平台运维。',
  };

  const segCat7: RevisionSegment = {
    segmentId: 'seg-cat7-std',
    projectId: 'proj-std',
    categoryId: 7,
    titlePrefix: '',
    insertedFinalText: '完成《便携式一体化生命支持系统技术要求》标准草案撰写。',
    conciseFinalText: '完成标准草案撰写。',
    rawConcatFallbackText: '7月完成《便携式一体化生命支持系统技术要求》标准草案初稿撰写。',
    mode: 'reverted',
    provenance: [
      {
        spanId: 'M07#actual.cat7.i0',
        month: 7,
        cellRef: 'B9',
        originalCategoryId: 7,
        quote: '便携式一体化生命支持系统标准草案 - 5',
      },
    ],
    aliasesMerged: [],
    phaseBadge: '原型研发(7月)',
    rationale: '回退原始月报拼接文本验证。',
  };

  const segCat8: RevisionSegment = {
    segmentId: 'seg-cat8-other',
    categoryId: 8,
    titlePrefix: '',
    insertedFinalText: '完成所内及部门领导交办的各项临时专项任务。',
    conciseFinalText: '完成领导交办的各项工作。',
    rawConcatFallbackText: '完成领导交办的各项工作。',
    mode: 'accepted',
    provenance: [
      {
        spanId: 'M10#actual.cat8.i0',
        month: 10,
        cellRef: 'B10',
        originalCategoryId: 8,
        quote: '部门日常与专项支撑 - 15',
      },
    ],
    aliasesMerged: [],
    phaseBadge: '持续运维(10月)',
    rationale: '常规综合事务汇总。',
  };

  const attachments: AttachmentImage[] | undefined = options?.withAttachments
    ? [
        {
          filename: 'mdes-dashboard.png',
          mimeType: 'image/png',
          data: createValidPngBytes(),
          caption: '图1 医疗器械产业数据系统（MDES）运行界面',
        },
        {
          filename: 'ragflow-pipeline.jpg',
          mimeType: 'image/jpeg',
          data: createValidJpegBytes(),
          caption: '图2 情报采集与知识检索工具链架构',
        },
      ]
    : undefined;

  return {
    meta: {
      year: 2026,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      horizontalContractCount: 1,
      horizontalRevenueWan: 50,
      attachments,
    },
    coveredMonths: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    missingMonths: [11, 12],
    totalAnnualDays,
    categories,
    projects: [],
    arbitrations: [],
    anomalies: [],
    ipRecords: [],
    projectSheetRecords: [],
    document: {
      coverYear: 2026,
      employeeName: '陈实',
      department: '传感与仪器中心',
      jobTitle: '工程师',
      goalsOverview:
        '围绕传感与仪器中心年度主责方向，聚焦“平台与工具链能力建设”开展工作：一是保障纵向课题关键节点与成果交付；二是以高质量研究报告支撑上级与所内重点任务。',
      categoryGoals: {
        1: '完成重点研发课题年度研究工作：\n【22超声】申请专利1项，配合项目验收。\n【23球管可靠性】完成中期验收。',
        2: '',
        3: '按期交付《光子CT（PCCT）专题报告》。',
        4: '',
        5: '支撑医疗装备重大专项动议材料、公共服务平台绩效报告与产业链图谱。',
        6: '建设“情报采集—文档归档—知识检索问答—报告生成”数字化工具链与MDES系统。',
        7: '承担标准草案撰写与材料完善工作。',
        8: '',
      },
      reportOverviewIntro: `2026年，本人工作以“科研项目执行 + 政府支撑材料 + 数字化工具链建设”并行推进，累计核定工作量${totalAnnualDays}天。`,
      reportOverviewPillars:
        '全年重点完成：1）纵向课题阶段性交付与验收；2）光子CT横向专题报告按期交付；3）重大专项动议与平台绩效材料支撑；4）MDES产业数据系统与内部RAG工具链上线。',
      flagshipSupportAchievements:
        '围绕医疗装备相关任务与公共服务平台材料，完成三年运行情况报告、绩效报告及5张显微镜产业链图谱编制。',
      flagshipTechAchievements:
        '建成医疗器械产业数据系统（MDES）及“情报采集—文档归档—知识检索问答—报告生成”内部工具链，累计入库285份国标并覆盖6本传感器期刊。',
      categoryExecutionIntro: {
        1: '共承担纵向课题2项，均为核心参与，全部按节点完成年度指标。',
        3: '参与执行横向项目1项，累计横向收入50万元，编制专题研究报告1份。',
      },
      categorySegments: {
        1: [segCat1A, segCat1B],
        2: [],
        3: [segCat3],
        4: [],
        5: [segCat5],
        6: [segCat6],
        7: [segCat7],
        8: [segCat8],
      },
      selfEvaluation:
        '本人在任务执行中注重数据质量、时间节点与证据可追溯性，能够将可靠性工程方法与数字化工具研发深度融合。',
      effortDirections:
        '一是进一步强化高水平论文、发明专利与标准成果转化；二是推动内部原型工具向高可靠工程化平台演进。',
      suggestions: '建议在部门层面持续推进共性知识库与AI检索基础设施平台化，提升跨课题复用效率。',
      lintFixesApplied: [],
    },
  };
}

const hasLibreOffice = spawnSync('libreoffice', ['--version'], { stdio: 'ignore' }).status === 0;

function convertDocxToPdfWithLibreOffice(docxBytes: Uint8Array, label: string): Uint8Array {
  const baseTmp = tmpdir();
  const tmpDir = mkdtempSync(join(baseTmp, `itei_docx_${label}_`));
  const loProfileDir = join(baseTmp, `lo_docx_test_${process.pid}_${label}_${Date.now()}`);
  const docxPath = join(tmpDir, `${label}.docx`);
  const pdfPath = join(tmpDir, `${label}.pdf`);
  try {
    writeFileSync(docxPath, docxBytes);
    execFileSync(
      'libreoffice',
      [
        `-env:UserInstallation=${pathToFileURL(loProfileDir).href}`,
        '--headless',
        '--convert-to',
        'pdf',
        '--outdir',
        tmpDir,
        docxPath,
      ],
      {
        stdio: 'pipe',
        timeout: 45_000,
        env: { ...process.env, HOME: baseTmp, TMPDIR: baseTmp },
      }
    );
    expect(existsSync(pdfPath)).toBe(true);
    const pdfBytes = readFileSync(pdfPath);
    expect(pdfBytes.byteLength).toBeGreaterThan(5000);
    expect(pdfBytes.subarray(0, 5).toString('ascii')).toBe('%PDF-');
    return new Uint8Array(pdfBytes);
  } finally {
    rmSync(tmpDir, { recursive: true, force: true });
    rmSync(loProfileDir, { recursive: true, force: true });
  }
}

describe('AC-008: docxExporter — 《仪综所年度考核表》清稿版与原生修订版 OOXML 导出', () => {
  it('contains zero Node-only imports or Buffer globals in src/exporters/docxExporter.ts (100% isomorphic Browser + Node)', () => {
    const source = readFileSync(
      join(process.cwd(), 'src/exporters/docxExporter.ts'),
      'utf8'
    );
    expect(source).not.toMatch(/from\s+['"]node:/);
    expect(source).not.toMatch(/from\s+['"](?:fs|path|child_process|crypto|stream|buffer|os)['"]/);
    expect(source).not.toMatch(/\bBuffer\b/);
  });

  it('generates a valid clean OOXML ZIP container with exact 27-paragraph cover, 32x10 grid (sum=8666 dxa), and vMerge structure', async () => {
    const ledger = buildSampleLedger();
    const bytes = await exportAnnualDocx(ledger);
    expect(bytes).toBeInstanceOf(Uint8Array);
    expect(bytes.byteLength).toBeGreaterThan(2000);

    const zip = await JSZip.loadAsync(bytes);
    const requiredFiles = [
      '[Content_Types].xml',
      '_rels/.rels',
      'word/document.xml',
      'word/styles.xml',
      'word/settings.xml',
      'word/_rels/document.xml.rels',
    ];
    for (const path of requiredFiles) {
      expect(zip.file(path), `missing ${path}`).not.toBeNull();
    }
    // Clean mode MUST NOT emit comments.xml or trackChanges
    expect(zip.file('word/comments.xml')).toBeNull();

    const settingsXml = await zip.file('word/settings.xml')!.async('string');
    expect(settingsXml).not.toContain('trackChanges');
    expect(settingsXml).not.toContain('trackRevisions');

    const docXml = await zip.file('word/document.xml')!.async('string');
    expect(docXml).not.toContain('<w:del ');
    expect(docXml).not.toContain('<w:ins ');
    expect(docXml).not.toContain('<w:commentRangeStart');

    const xmlDoc = parseXmlDocument(docXml);
    expect(xmlDoc.getElementsByTagName('parsererror').length).toBe(0);

    // Verify cover page texts before table
    const body = xmlDoc.getElementsByTagName('w:body')[0];
    expect(body).toBeDefined();

    const preTableParas: Array<typeof body> = [];
    let tblEl: typeof body | null = null;
    for (const child of Array.from(body.children)) {
      if (isTag(child, 'w:tbl')) {
        tblEl = child;
        break;
      }
      if (isTag(child, 'w:p')) {
        preTableParas.push(child);
      }
    }
    expect(tblEl).not.toBeNull();
    expect(preTableParas.length).toBe(27);

    const coverTexts = preTableParas.map((p) =>
      Array.from(p.getElementsByTagName('w:t'))
        .map((t) => t.textContent ?? '')
        .join('')
    );
    expect(coverTexts).toContain('仪综所2026年度');
    expect(coverTexts).toContain('考核表');
    expect(coverTexts.some((t) => t.includes('姓    名：') && t.includes('陈实'))).toBe(true);
    expect(coverTexts.some((t) => t.includes('部    门：') && t.includes('传感与仪器中心'))).toBe(true);
    expect(coverTexts.some((t) => t.includes('技术职务：') && t.includes('工程师'))).toBe(true);

    // Verify exact 10-column tblGrid = [824, 534, 1114, 1236, 775, 357, 1366, 231, 997, 1232] (sum = 8666)
    const gridCols = Array.from(tblEl!.getElementsByTagName('w:gridCol')).map((col) =>
      Number(col.getAttribute('w:w'))
    );
    expect(gridCols).toEqual([824, 534, 1114, 1236, 775, 357, 1366, 231, 997, 1232]);
    expect(gridCols.reduce((a, b) => a + b, 0)).toBe(8666);

    // Verify exact 32 rows (TR 00 .. TR 31) and every row spans 10 grid columns
    const rows = Array.from(tblEl!.children).filter((el) => isTag(el, 'w:tr'));
    expect(rows.length).toBe(32);

    rows.forEach((tr, rowIdx) => {
      const cells = Array.from(tr.children).filter((el) => isTag(el, 'w:tc'));
      const spanSum = cells.reduce((sum, tc) => {
        const gsEl = tc.getElementsByTagName('w:gridSpan')[0];
        const span = gsEl ? Number(gsEl.getAttribute('w:val')) : 1;
        return sum + span;
      }, 0);
      expect(spanSum, `TR ${rowIdx} gridSpan sum`).toBe(10);
    });

    // Verify vMerge structure on TR 02..06, TR 08..15, and TR 22..23 (weighted total score column)
    const getRowVMerges = (rowIdx: number): string[] => {
      const cells = Array.from(rows[rowIdx].children).filter((el) => isTag(el, 'w:tc'));
      return cells.map((tc) => {
        const vm = tc.getElementsByTagName('w:vMerge')[0];
        if (!vm) return 'none';
        return vm.getAttribute('w:val') ?? 'continue';
      });
    };

    expect(getRowVMerges(2)).toEqual(['restart']);
    for (const r of [3, 4, 5, 6]) {
      expect(getRowVMerges(r)).toEqual(['continue']);
    }

    expect(getRowVMerges(8)).toEqual(['restart']);
    for (const r of [9, 10, 11, 12, 13, 14, 15]) {
      expect(getRowVMerges(r)).toEqual(['continue']);
    }

    // TR 22..31: 二、考核结果 scoring matrix
    expect(getRowVMerges(22)).toEqual(['none', 'none', 'none', 'restart']);
    expect(getRowVMerges(23)).toEqual([
      'none',
      'none',
      'none',
      'none',
      'none',
      'none',
      'continue',
    ]);

    const rowText = (rowIdx: number): string =>
      Array.from(rows[rowIdx].getElementsByTagName('w:t'))
        .map((t) => t.textContent ?? '')
        .join('');

    expect(rowText(0)).toBe('一、本人述职');
    expect(rowText(1)).toBe('（一）2026年初确立的工作目标');
    expect(rowText(7)).toBe('（二）述职报告');
    expect(rowText(16)).toBe('（三）自我评价及努力方向');
    expect(rowText(18)).toContain('（四）对本部门及全所工作的意见建议');
    expect(rowText(20)).toBe('二、考核结果');
    expect(rowText(21)).toBe('（一）年度考核评价得分');
    expect(rowText(22)).toContain('本部门职工对干部评价');
    expect(rowText(22)).toContain('干部年度自评、互评及所领导评价');
    expect(rowText(22)).toContain('当年中层干部月考核');
    expect(rowText(25)).toBe('（二）考核领导小组建议考核档次');
    expect(rowText(26)).toBe('优秀合格基本合格不合格');
    expect(rowText(28)).toBe('（三）批准年度考核档次');
    expect(rowText(29)).toBe('优秀合格基本合格不合格');
    expect(rowText(30)).toContain('单位公章');
    expect(rowText(31)).toContain('备注');
  });

  it('aligns with 2025 reference Word styles: compatibilityMode=14, 仿宋 #000000, grid-snapped headings, snapToGrid=0 body paragraphs (14pt), and 10.5pt/11pt/12pt scoring & signature rows with ZERO 13.5pt/#1F2329', async () => {
    const ledger = buildSampleLedger();
    const bytes = await exportAnnualDocx(ledger);
    const zip = await JSZip.loadAsync(bytes);
    const docXml = await zip.file('word/document.xml')!.async('string');
    const stylesXml = await zip.file('word/styles.xml')!.async('string');
    const settingsXml = await zip.file('word/settings.xml')!.async('string');

    // 1. Word 2010 CJK table layout compatibility engine (compatibilityMode=14 + adjustLineHeightInTable)
    expect(settingsXml).toContain('w:name="compatibilityMode"');
    expect(settingsXml).toContain('w:val="14"');
    expect(settingsXml).toContain('<w:adjustLineHeightInTable/>');

    // 2. Strictly forbid historical Feishu paste pollution (13.5pt w:sz="27" & #1F2329)
    expect(docXml).not.toMatch(/w:sz\s+w:val="27"/);
    expect(docXml).not.toMatch(/w:szCs\s+w:val="27"/);
    expect(docXml.toUpperCase()).not.toContain('1F2329');
    expect(stylesXml).not.toMatch(/w:sz\s+w:val="27"/);
    expect(stylesXml.toUpperCase()).not.toContain('1F2329');

    const xmlDoc = parseXmlDocument(docXml);
    const tbl = xmlDoc.getElementsByTagName('w:tbl')[0];
    const rows = Array.from(tbl.children).filter((el) => isTag(el, 'w:tr'));

    // 3. TR[8] report headings snap to 312 dxa docGrid (no snapToGrid="0"), while indented body paras disable snapToGrid
    const tr08Paras = Array.from(rows[8].getElementsByTagName('w:p'));
    const overviewHeading = tr08Paras.find((p) => (p.textContent ?? '').trim() === '1.总体概述')!;
    const cat1Heading = tr08Paras.find((p) => (p.textContent ?? '').includes('（1）纵向项目执行（71天）'))!;
    expect(overviewHeading.getElementsByTagName('w:snapToGrid').length).toBe(0);
    expect(cat1Heading.getElementsByTagName('w:snapToGrid').length).toBe(0);

    const indentedBodyParas = tr08Paras.filter(
      (p) => p.getElementsByTagName('w:ind')[0]?.getAttribute('w:firstLineChars') === '200',
    );
    expect(indentedBodyParas.length).toBeGreaterThan(5);
    for (const bp of indentedBodyParas) {
      expect(bp.getElementsByTagName('w:snapToGrid')[0]?.getAttribute('w:val')).toBe('0');
    }

    // 4. TR[19] signature & TR[22..23] score headers use 10.5pt (w:sz="21"), TR[27] date uses 12pt (w:sz="24"), TR[30..31] use 11pt (w:sz="22")
    const getFirstRunSz = (trIdx: number): string | null =>
      rows[trIdx].getElementsByTagName('w:r')[0]?.getElementsByTagName('w:sz')[0]?.getAttribute('w:val') ?? null;
    expect(getFirstRunSz(19)).toBe('21');
    expect(getFirstRunSz(22)).toBe('21');
    expect(getFirstRunSz(23)).toBe('21');
    expect(getFirstRunSz(30)).toBe('22');
    expect(getFirstRunSz(31)).toBe('22');
    const tr27Runs = Array.from(rows[27].getElementsByTagName('w:r'));
    expect(tr27Runs[tr27Runs.length - 1]?.getElementsByTagName('w:sz')[0]?.getAttribute('w:val')).toBe('24');

    // 5. All table runs enforce pure black #000000 and 仿宋 across ascii/hAnsi/eastAsia
    const tableRuns = Array.from(tbl.getElementsByTagName('w:r'));
    expect(tableRuns.length).toBeGreaterThan(30);
    for (const [idx, r] of tableRuns.entries()) {
      const rPr = r.getElementsByTagName('w:rPr')[0];
      expect(rPr, `table run #${idx} missing w:rPr`).toBeDefined();

      const szVal = rPr.getElementsByTagName('w:sz')[0]?.getAttribute('w:val');
      expect(['21', '22', '24', '28'], `table run #${idx} w:sz`).toContain(szVal);

      const color = rPr.getElementsByTagName('w:color')[0];
      expect(color?.getAttribute('w:val'), `table run #${idx} w:color`).toBe('000000');

      const rFonts = rPr.getElementsByTagName('w:rFonts')[0];
      expect(rFonts, `table run #${idx} missing w:rFonts`).toBeDefined();
      expect(rFonts.getAttribute('w:hint')).toBe('eastAsia');
      expect(rFonts.getAttribute('w:ascii')).toBe('仿宋');
      expect(rFonts.getAttribute('w:hAnsi')).toBe('仿宋');
      expect(rFonts.getAttribute('w:eastAsia')).toBe('仿宋');
      expect(['仿宋', 'Times New Roman']).toContain(rFonts.getAttribute('w:cs'));
    }
  });

  it('renders 0-day categories as bold headers without （0天） or "无", active categories with （XX天）, and respects RevisionSegment.mode', async () => {
    const ledger = buildSampleLedger();
    const bytes = await exportAnnualDocx(ledger);
    const zip = await JSZip.loadAsync(bytes);
    const docXml = await zip.file('word/document.xml')!.async('string');

    const xmlDoc = parseXmlDocument(docXml);
    const tbl = xmlDoc.getElementsByTagName('w:tbl')[0];
    const tr08 = Array.from(tbl.children).filter((el) => isTag(el, 'w:tr'))[8];

    const tr08Paras = Array.from(tr08.getElementsByTagName('w:p'));
    const paraTexts = tr08Paras.map((p) => ({
      text: Array.from(p.getElementsByTagName('w:t'))
        .map((t) => t.textContent ?? '')
        .join(''),
      isBold: p.getElementsByTagName('w:b').length > 0,
    }));

    // Active categories carry exact reconciled days
    expect(paraTexts).toContainEqual({ text: '（1）纵向项目执行（71天）', isBold: true });
    expect(paraTexts).toContainEqual({ text: '（3）横向项目执行（25天）', isBold: true });
    expect(paraTexts).toContainEqual({ text: '（5）政府支撑（28天）', isBold: true });
    expect(paraTexts).toContainEqual({ text: '（6）实验室和平台运维（114.5天）', isBold: true });
    expect(paraTexts).toContainEqual({ text: '（7）标准化工作（5天）', isBold: true });
    expect(paraTexts).toContainEqual({ text: '（8）其他（15天）', isBold: true });

    // 0-day categories MUST render bold header with NO （0天） and NO "无" paragraph after them
    const cat2Idx = paraTexts.findIndex((p) => p.text === '（2）纵向项目申报');
    expect(cat2Idx).toBeGreaterThan(-1);
    expect(paraTexts[cat2Idx].isBold).toBe(true);
    expect(paraTexts[cat2Idx + 1]?.text).toBe('（3）横向项目执行（25天）');

    const cat4Idx = paraTexts.findIndex((p) => p.text === '（4）横向项目策划');
    expect(cat4Idx).toBeGreaterThan(-1);
    expect(paraTexts[cat4Idx].isBold).toBe(true);
    expect(paraTexts[cat4Idx + 1]?.text).toBe('（5）政府支撑（28天）');

    expect(docXml).not.toContain('（0天）');
    expect(paraTexts.some((p) => p.text.trim() === '无')).toBe(false);

    // Check RevisionSegment.mode resolution:
    // - segCat1B is 'concise' -> uses conciseFinalText
    expect(paraTexts.some((p) => p.text === '【23球管可靠性】完成中期验收。')).toBe(true);
    // - segCat5 is 'custom' -> uses customText
    expect(paraTexts.some((p) => p.text.includes('完成公共服务平台三年运行情况报告与5张显微镜产业链图谱'))).toBe(
      true
    );
    // - segCat7 is 'reverted' -> uses rawConcatFallbackText
    expect(paraTexts.some((p) => p.text === '7月完成《便携式一体化生命支持系统技术要求》标准草案初稿撰写。')).toBe(
      true
    );
  });

  it('emits valid native OOXML Track Changes (<w:del><w:delText>, <w:ins><w:t>), unique w:id integers, comments.xml provenance, and <w:trackChanges/> in trackChangesMode', async () => {
    const ledger = buildSampleLedger();
    const bytes = await exportAnnualDocx(ledger, {
      trackChangesMode: true,
      authorName: 'ITEIAnnual 审计引擎',
      exportedAtIso: '2026-12-14T09:30:00Z',
    });

    const zip = await JSZip.loadAsync(bytes);
    expect(zip.file('word/comments.xml')).not.toBeNull();

    const contentTypesXml = await zip.file('[Content_Types].xml')!.async('string');
    expect(contentTypesXml).toContain('/word/comments.xml');
    expect(contentTypesXml).toContain(
      'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'
    );

    const relsXml = await zip.file('word/_rels/document.xml.rels')!.async('string');
    expect(relsXml).toContain(
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
    );
    expect(relsXml).toContain('comments.xml');

    const settingsXml = await zip.file('word/settings.xml')!.async('string');
    expect(settingsXml).toContain('<w:trackChanges/>');

    const docXml = await zip.file('word/document.xml')!.async('string');
    const commentsXml = await zip.file('word/comments.xml')!.async('string');

    const xmlDoc = parseXmlDocument(docXml);
    const xmlComments = parseXmlDocument(commentsXml);
    expect(xmlDoc.getElementsByTagName('parsererror').length).toBe(0);
    expect(xmlComments.getElementsByTagName('parsererror').length).toBe(0);

    // 1. Validate <w:del> strictly uses <w:delText xml:space="preserve"> and NEVER <w:t>
    const delNodes = Array.from(xmlDoc.getElementsByTagName('w:del'));
    expect(delNodes.length).toBeGreaterThanOrEqual(3); // segCat1A, segCat3, segCat6
    for (const del of delNodes) {
      expect(del.getElementsByTagName('w:t').length).toBe(0);
      const delTexts = Array.from(del.getElementsByTagName('w:delText'));
      expect(delTexts.length).toBeGreaterThan(0);
      for (const dt of delTexts) {
        expect(dt.getAttribute('xml:space')).toBe('preserve');
      }
      expect(del.getAttribute('w:author')).toBe('ITEIAnnual 审计引擎');
      expect(del.getAttribute('w:date')).toBe('2026-12-14T09:30:00Z');
      // Must NOT hardcode strike or red color in w:rPr
      expect(del.getElementsByTagName('w:strike').length).toBe(0);
    }

    // 2. Validate <w:ins> strictly uses <w:t> and NEVER <w:delText>
    const insNodes = Array.from(xmlDoc.getElementsByTagName('w:ins'));
    expect(insNodes.length).toBeGreaterThanOrEqual(5);
    for (const ins of insNodes) {
      expect(ins.getElementsByTagName('w:delText').length).toBe(0);
      expect(ins.getElementsByTagName('w:t').length).toBeGreaterThan(0);
      expect(ins.getAttribute('w:author')).toBe('ITEIAnnual 审计引擎');
      expect(ins.getAttribute('w:date')).toBe('2026-12-14T09:30:00Z');
      expect(ins.getElementsByTagName('w:u').length).toBe(0);
    }

    // 3. Validate document-wide unique integer w:id across all revisions and comments
    const seenAnnotationIds = new Set<number>();
    for (const rev of [...delNodes, ...insNodes]) {
      const rawId = rev.getAttribute('w:id');
      expect(rawId).toMatch(/^\d+$/);
      const id = Number(rawId);
      expect(seenAnnotationIds.has(id), `duplicate revision w:id=${id}`).toBe(false);
      seenAnnotationIds.add(id);
    }

    const commentNodes = Array.from(xmlComments.getElementsByTagName('w:comment'));
    expect(commentNodes.length).toBeGreaterThanOrEqual(6);

    const rangeStarts = Array.from(xmlDoc.getElementsByTagName('w:commentRangeStart')).map((el) =>
      Number(el.getAttribute('w:id'))
    );
    const rangeEnds = Array.from(xmlDoc.getElementsByTagName('w:commentRangeEnd')).map((el) =>
      Number(el.getAttribute('w:id'))
    );
    const commentRefs = Array.from(xmlDoc.getElementsByTagName('w:commentReference')).map((el) =>
      Number(el.getAttribute('w:id'))
    );

    const commentIds = commentNodes.map((c) => {
      const rawId = c.getAttribute('w:id');
      expect(rawId).toMatch(/^\d+$/);
      const id = Number(rawId);
      expect(seenAnnotationIds.has(id), `comment w:id=${id} collides with another id`).toBe(false);
      seenAnnotationIds.add(id);
      return id;
    });

    expect(rangeStarts).toEqual(commentIds);
    expect(rangeEnds).toEqual(commentIds);
    expect(commentRefs).toEqual(commentIds);

    // 4. Verify monthly provenance content inside word/comments.xml
    expect(commentsXml).toContain('5月 B8');
    expect(commentsXml).toContain('10月 B8');
    expect(commentsXml).toContain('调研设计(5月) → 原型研发(6月) → 系统迭代(10月)');
    expect(commentsXml).toContain('医疗装备数据调研');
    expect(commentsXml).toContain('LATEST_WINS');
  });

  it('embeds PNG/JPEG attachments at 5,365,750 EMU width with valid relationships and sanitizes XML special/control characters', async () => {
    const ledger = buildSampleLedger({ withAttachments: true, withXmlEdgeChars: true });
    const bytes = await exportAnnualDocx(ledger, {
      trackChangesMode: true,
      authorName: '测试员 <Admin & "QA">',
    });

    const zip = await JSZip.loadAsync(bytes);
    const contentTypesXml = await zip.file('[Content_Types].xml')!.async('string');
    const relsXml = await zip.file('word/_rels/document.xml.rels')!.async('string');
    const docXml = await zip.file('word/document.xml')!.async('string');
    const commentsXml = await zip.file('word/comments.xml')!.async('string');

    // Control characters \x00-\x08, \x0B, \x0C, \x0E-\x1F MUST be stripped completely
    // eslint-disable-next-line no-control-regex
    expect(docXml).not.toMatch(/[\x00-\x08\x0B\x0C\x0E-\x1F]/);
    // eslint-disable-next-line no-control-regex
    expect(commentsXml).not.toMatch(/[\x00-\x08\x0B\x0C\x0E-\x1F]/);

    // XML must parse with zero errors despite &, <, >, ", ' and control chars in source
    const xmlDoc = parseXmlDocument(docXml);
    expect(xmlDoc.getElementsByTagName('parsererror').length).toBe(0);
    expect(docXml).toContain('A&amp;B &lt;C&gt;');

    // Content types and relationships for PNG and JPEG
    expect(contentTypesXml).toContain('image/png');
    expect(contentTypesXml).toContain('image/jpeg');
    expect(zip.file('word/media/image1.png')).not.toBeNull();
    expect(zip.file('word/media/image2.jpg')).not.toBeNull();
    expect(relsXml).toContain('media/image1.png');
    expect(relsXml).toContain('media/image2.jpg');

    // Check wp:inline width = 5,365,750 EMU (14.90 cm) and proportional cy for 160x90 PNG (3,018,234 EMU)
    const inlines = Array.from(xmlDoc.getElementsByTagName('wp:inline'));
    expect(inlines.length).toBe(2);
    const extent0 = inlines[0].getElementsByTagName('wp:extent')[0];
    expect(extent0.getAttribute('cx')).toBe('5365750');
    expect(extent0.getAttribute('cy')).toBe(String(Math.round((5365750 * 90) / 160)));

    const extent1 = inlines[1].getElementsByTagName('wp:extent')[0];
    expect(extent1.getAttribute('cx')).toBe('5365750');
    expect(extent1.getAttribute('cy')).toBe(String(Math.round((5365750 * 1) / 2)));

    const blips = Array.from(xmlDoc.getElementsByTagName('a:blip'));
    expect(blips.length).toBe(2);
    for (const blip of blips) {
      const embedId = blip.getAttribute('r:embed');
      expect(embedId).toBeTruthy();
      expect(relsXml).toContain(`Id="${embedId}"`);
    }
  });

  it.skipIf(!hasLibreOffice)(
    'passes Headless LibreOffice PDF conversion smoke gate for BOTH clean .docx and track-changes .docx',
    async () => {
    const ledger = buildSampleLedger({ withAttachments: true, withXmlEdgeChars: true });

    const cleanDocx = await exportAnnualDocx(ledger, { trackChangesMode: false });
    const trackDocx = await exportAnnualDocx(ledger, {
      trackChangesMode: true,
      authorName: 'ITEIAnnual 归并引擎',
      exportedAtIso: '2026-12-14T10:00:00Z',
    });

    const cleanPdf = convertDocxToPdfWithLibreOffice(cleanDocx, 'clean');
    const trackPdf = convertDocxToPdfWithLibreOffice(trackDocx, 'track_changes');

    expect(cleanPdf.byteLength).toBeGreaterThan(5000);
    expect(trackPdf.byteLength).toBeGreaterThan(5000);
  }, 60000);
});

function buildSampleFinalizedDocument(overrides?: Partial<FinalizedDocument>): FinalizedDocument {
  const categories = {} as Record<ITEICategoryId, FinalizedCategoryBlock>;
  const orderedCategoryBlocks: FinalizedCategoryBlock[] = [];

  for (const def of ITEI_CATEGORIES) {
    const centiMap: Record<ITEICategoryId, number> = {
      1: 125, // 1.25天 精确校验
      2: 0, // 0天类别：仅加粗标题，无（0天）无"无"
      3: 334, // 3.34天 精确校验
      4: 0,
      5: 0,
      6: 0,
      7: 0,
      8: 200,
    };
    const reconciledCentiDays = centiMap[def.id];
    const block: FinalizedCategoryBlock = {
      categoryId: def.id,
      categoryName: def.name,
      fullLabel: def.fullLabel,
      reconciledCentiDays,
      nonProjectAdjustmentCentiDays: def.id === 8 ? 200 : 0,
      validItemCount: def.id === 1 ? 2 : def.id === 3 ? 1 : 0,
      ...(def.id === 1 ? { introText: '共承担纵向课题2项，精确工时1.25天。' } : {}),
      segments:
        def.id === 1
          ? [
              {
                segmentId: 'seg-fin-1',
                entityId: 'ent-1',
                categoryId: 1,
                role: 'project',
                spanSignature: '10:M01#actual',
                titlePrefix: '【23球管】',
                resolvedBodyText: '完成可靠性试验；核验数据口径并归档报告。',
                renderedFullText: '【23球管】完成可靠性试验；核验数据口径并归档报告。',
                isCustomOverridden: true,
                reconciledCentiDays: 125,
                activeMonths: [1, 2],
                clauses: [],
                sourceSpanIds: ['M01#actual'],
              },
              {
                segmentId: 'seg-fin-cleared',
                entityId: 'ent-cleared',
                categoryId: 1,
                role: 'project',
                spanSignature: '10:M02#actual',
                listIndexLabel: '（2）',
                titlePrefix: '【已清空项目】',
                resolvedBodyText: '',
                renderedFullText: '',
                isCustomOverridden: true,
                reconciledCentiDays: 0,
                activeMonths: [2],
                clauses: [],
                sourceSpanIds: ['M02#actual'],
              },
            ]
          : def.id === 3
            ? [
                {
                  segmentId: 'seg-fin-scattered',
                  categoryId: 3,
                  role: 'scattered_item',
                  spanSignature: '10:M03#actual',
                  listIndexLabel: '（1）',
                  titlePrefix: '',
                  resolvedBodyText: '完成横向专题资料搜集与方案论证。',
                  renderedFullText: '（1）完成横向专题资料搜集与方案论证。',
                  isCustomOverridden: false,
                  reconciledCentiDays: 334,
                  activeMonths: [3],
                  clauses: [],
                  sourceSpanIds: ['M03#actual'],
                },
              ]
            : def.id === 8
              ? [
                  {
                    segmentId: 'seg-fin-adj',
                    categoryId: 8,
                    role: 'category_adjustment',
                    spanSignature: 'cat_adj:8',
                    titlePrefix: '',
                    resolvedBodyText: '本类别核定未列明项目工时2天，按原表汇总保留。',
                    renderedFullText: '本类别核定未列明项目工时2天，按原表汇总保留。',
                    isCustomOverridden: false,
                    reconciledCentiDays: 200,
                    activeMonths: [9],
                    clauses: [],
                    sourceSpanIds: [],
                  },
                ]
              : [],
    };
    categories[def.id] = block;
    orderedCategoryBlocks.push(block);
  }

  return {
    documentRevision: 3,
    accountScope: 'acct-test',
    yearKey: 'year:2026',
    sessionEpoch: 2,
    sourceManifestHash: 'manifest-abc',
    coverYear: 2026,
    employeeName: '林远航',
    department: '测试部门',
    jobTitle: '高级工程师',
    coveredMonths: [1, 2, 3, 9],
    missingMonths: [4, 5, 6, 7, 8, 10, 11, 12],
    totalAnnualCentiDays: 659,
    goalsOverview: '聚焦全年主责目标；强化证据可追溯性。',
    categoryGoals: {
      1: '推进纵向研究。',
      2: '',
      3: '完成横向论证。',
      4: '',
      5: '',
      6: '',
      7: '',
      8: '',
    },
    reportOverviewIntro: '2026年累计核定工作量6.59天，其中纵向1.25天、横向3.34天。',
    reportOverviewPillars: '1）纵向试验验证；2）横向论证交付。',
    flagshipProjectIds: ['ent-1'],
    flagshipSupportAchievements: '完成关键支撑报告1份。',
    flagshipTechAchievements: '完成可靠性验证闭环；形成标准建议。',
    categoryExecutionIntro: {
      1: '共承担纵向课题2项，精确工时1.25天。',
    },
    categories,
    orderedCategoryBlocks,
    selfEvaluation: '工作严谨；注重事实与数据闭环。',
    effortDirections: '持续深化核心技术攻关。',
    suggestions: '加强共性工具复用。',
    nextYearMotto: DEFAULT_NEXT_YEAR_MOTTO,
    ...overrides,
  };
}

function buildMinimalStubDeck(documentRevision: number): SlideDeckCompiled {
  return {
    documentRevision,
    optionsRevision: 1,
    density: 'comprehensive',
    nextYearMotto: DEFAULT_NEXT_YEAR_MOTTO,
    widthEmu: 12_192_000,
    heightEmu: 6_858_000,
    widthPt: 960,
    heightPt: 540,
    widthIn: 13.333333333333334,
    heightIn: 7.5,
    totalSlides: 1,
    slides: [],
    scope: {
      density: 'comprehensive',
      nextYearMotto: DEFAULT_NEXT_YEAR_MOTTO,
      includedCategoryIds: [1, 3, 8],
      skippedZeroCategoryIds: [2, 4, 5, 6, 7],
      includedSegmentIds: [],
      selectedClauseIdsBySegment: {},
      summaryNote: 'test',
    },
    capacityWarnings: [],
  };
}

describe('P03/P05: exportFinalizedDocx & exportDeliverableBundleZip', () => {
  it('contains zero Node-only imports or Buffer globals in src/exporters/zipExporter.ts', () => {
    const source = readFileSync(join(process.cwd(), 'src/exporters/zipExporter.ts'), 'utf8');
    expect(source).not.toMatch(/from\s+['"]node:/);
    expect(source).not.toMatch(/from\s+['"](?:fs|path|child_process|crypto|stream|buffer|os)['"]/);
    expect(source).not.toMatch(/\bBuffer\b/);
  });

  it('exportFinalizedDocx produces a pure clean OOXML docx honoring exact CentiDays, listIndexLabel, active clears, and zero comments/revisions/media', async () => {
    const finalized = buildSampleFinalizedDocument();
    const bytes = await exportFinalizedDocx(finalized, {
      exportedAtIso: '2026-12-21T08:00:00Z',
    });

    const zip = await JSZip.loadAsync(bytes);
    expect(zip.file('word/comments.xml')).toBeNull();
    expect(Object.keys(zip.files).some((k) => k.startsWith('word/media/'))).toBe(false);

    const settingsXml = await zip.file('word/settings.xml')!.async('string');
    expect(settingsXml).not.toContain('trackChanges');
    expect(settingsXml).not.toContain('trackRevisions');

    const docXml = await zip.file('word/document.xml')!.async('string');
    expect(docXml).not.toContain('<w:del ');
    expect(docXml).not.toContain('<w:ins ');
    expect(docXml).not.toContain('<w:commentRangeStart');
    expect(docXml).not.toContain('<w:commentRangeEnd');
    expect(docXml).not.toContain('<w:commentReference');
    expect(docXml).not.toContain('<wp:inline');
    expect(docXml).not.toContain('<a:blip');

    // Exact CentiDays formatting (never 1.3天 or 3.3天)
    expect(docXml).toContain('（1）纵向项目执行（1.25天）');
    expect(docXml).toContain('（3）横向项目执行（3.34天）');
    expect(docXml).toContain('（8）其他（2天）');
    expect(docXml).not.toContain('1.3天');
    expect(docXml).not.toContain('（0天）');

    // Active clear "" MUST NOT render fallback text or dangling prefix/index
    expect(docXml).not.toContain('已清空项目');

    // listIndexLabel and titlePrefix rendered cleanly
    const xmlDoc = parseXmlDocument(docXml);
    expect(xmlDoc.getElementsByTagName('parsererror').length).toBe(0);
    const tbl = xmlDoc.getElementsByTagName('w:tbl')[0];
    const gridCols = Array.from(tbl.getElementsByTagName('w:gridCol')).map((c) =>
      Number(c.getAttribute('w:w')),
    );
    expect(gridCols.reduce((a, b) => a + b, 0)).toBe(8666);
    expect(Array.from(tbl.children).filter((el) => isTag(el, 'w:tr')).length).toBe(32);

    const tr08 = Array.from(tbl.children).filter((el) => isTag(el, 'w:tr'))[8];
    const paraTexts = Array.from(tr08.getElementsByTagName('w:p')).map((p) =>
      Array.from(p.getElementsByTagName('w:t'))
        .map((t) => t.textContent ?? '')
        .join(''),
    );
    expect(paraTexts).toContain('【23球管】完成可靠性试验；核验数据口径并归档报告。');
    expect(paraTexts).toContain('（1）完成横向专题资料搜集与方案论证。');
    expect(paraTexts).toContain('（2）纵向项目申报');
    expect(paraTexts.some((t) => t.trim() === '无')).toBe(false);
    expect(docXml).toContain('工作严谨；注重事实与数据闭环。');
    expect(docXml).toContain('林远航');
    expect(docXml).toContain('高级工程师');
  });

  it('exportDeliverableBundleZip strictly emits exactly 2 whitelisted files (.docx + .pptx) from the same snapshot', async () => {
    const finalized = buildSampleFinalizedDocument();
    const deck = buildMinimalStubDeck(finalized.documentRevision);
    const expectedDocx = await exportFinalizedDocx(finalized, {
      exportedAtIso: '2026-12-21T08:00:00Z',
    });
    const expectedPptx = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3, 4]);

    const result = await exportDeliverableBundleZip({
      finalized,
      slideDeck: deck,
      exportedAtIso: '2026-12-21T08:00:00Z',
      generatePptx: async () => expectedPptx,
    });

    expect(result.filenames).toEqual([
      '仪综所2026年度考核表_林远航.docx',
      '2026年度工作总结述职报告_林远航.pptx',
    ]);
    expect(result.docxBytes).toEqual(expectedDocx);
    expect(result.pptxBytes).toEqual(expectedPptx);

    const zip = await JSZip.loadAsync(result.zipBytes);
    const entryNames = Object.keys(zip.files).filter((k) => !zip.files[k].dir);
    expect(entryNames).toHaveLength(2);
    expect(entryNames.sort()).toEqual([...result.filenames].sort());
    expect(entryNames.some((n) => /\.(xlsx|json)$/i.test(n))).toBe(false);

    const zippedDocx = await zip.file(result.filenames[0])!.async('uint8array');
    const zippedPptx = await zip.file(result.filenames[1])!.async('uint8array');
    expect(zippedDocx).toEqual(expectedDocx);
    expect(zippedPptx).toEqual(expectedPptx);
  });

  it('exportDeliverableBundleZip atomically rejects on failure, empty bytes, stale deck revision, or invalid filenames', async () => {
    const finalized = buildSampleFinalizedDocument();
    const deck = buildMinimalStubDeck(finalized.documentRevision);
    const nonEmpty = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);

    await expect(
      exportDeliverableBundleZip({
        finalized,
        slideDeck: deck,
        generateDocx: async () => {
          throw new Error('docx failed');
        },
        generatePptx: async () => nonEmpty,
      }),
    ).rejects.toThrow('docx failed');

    await expect(
      exportDeliverableBundleZip({
        finalized,
        slideDeck: deck,
        generateDocx: async () => nonEmpty,
        generatePptx: async () => {
          throw new Error('pptx failed');
        },
      }),
    ).rejects.toThrow('pptx failed');

    await expect(
      exportDeliverableBundleZip({
        finalized,
        slideDeck: deck,
        generateDocx: async () => new Uint8Array(0),
        generatePptx: async () => nonEmpty,
      }),
    ).rejects.toThrow(/为空/);

    await expect(
      exportDeliverableBundleZip({
        finalized,
        slideDeck: deck,
        generateDocx: async () => nonEmpty,
        generatePptx: async () => new Uint8Array(0),
      }),
    ).rejects.toThrow(/为空/);

    await expect(
      exportDeliverableBundleZip({
        finalized,
        slideDeck: buildMinimalStubDeck(finalized.documentRevision + 1),
        generateDocx: async () => nonEmpty,
        generatePptx: async () => nonEmpty,
      }),
    ).rejects.toThrow(/不一致/);

    await expect(
      exportDeliverableBundleZip({
        finalized,
        slideDeck: deck,
        docxFilename: '../evil.xlsx',
        generateDocx: async () => nonEmpty,
        generatePptx: async () => nonEmpty,
      }),
    ).rejects.toThrow(/路径分隔符/);

    await expect(
      exportDeliverableBundleZip({
        finalized,
        slideDeck: deck,
        pptxFilename: 'ledger.xlsx',
        generateDocx: async () => nonEmpty,
        generatePptx: async () => nonEmpty,
      }),
    ).rejects.toThrow(/扩展名必须为 \.pptx/);
  });
});
