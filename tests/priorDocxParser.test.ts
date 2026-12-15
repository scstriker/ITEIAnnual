import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parsePriorAnnualDocx } from '../src/core/priorDocxParser';

const FIXTURE_PATH = resolve(__dirname, 'fixtures/chenshi_2025_annual.docx');

async function buildSyntheticDocx(
  documentXml: string,
  mediaFiles: Record<string, Uint8Array> = {},
): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>',
  );
  zip.file('word/document.xml', documentXml);
  for (const [path, data] of Object.entries(mediaFiles)) {
    zip.file(path, data);
  }
  return zip.generateAsync({ type: 'uint8array' });
}

describe('parsePriorAnnualDocx (AC-003)', () => {
  it('accurately extracts cover metadata, goals, aliases, evaluations, and media count from real chenshi_2025_annual.docx (Uint8Array)', async () => {
    const buf = readFileSync(FIXTURE_PATH);
    const uint8 = new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);

    const baseline = await parsePriorAnnualDocx(uint8);

    // 1. Cover metadata
    expect(baseline.year).toBe(2025);
    expect(baseline.employeeName).toBe('陈实');
    expect(baseline.department).toBe('传感与仪器中心');
    expect(baseline.jobTitle).toBe('工程师');

    // 2. （一）年初确立的工作目标
    expect(baseline.annualGoalsOverview).toContain('围绕传感与仪器中心年度主责方向');
    expect(baseline.annualGoalsOverview).toContain('聚焦“平台与工具链能力建设”开展工作');

    expect(baseline.categoryGoals[1]).toContain('完成3项课题任务的2025年度研究工作');
    expect(baseline.categoryGoals[1]).toContain('【22超声】');
    expect(baseline.categoryGoals[1]).toContain('【医养康一体化】');
    expect(baseline.categoryGoals[1]).toContain('【23球管可靠性】');
    expect(baseline.categoryGoals[2]).toBe('');
    expect(baseline.categoryGoals[3]).toBe('按期交付《光子CT（PCCT）专题报告》。');
    expect(baseline.categoryGoals[4]).toBe('');
    expect(baseline.categoryGoals[5]).toContain('支撑医疗装备重大专项动议与相关材料');
    expect(baseline.categoryGoals[6]).toContain('情报采集—文档归档—知识检索问答—报告生成');
    expect(baseline.categoryGoals[7]).toBe('承担标准草案撰写与材料完善工作');
    expect(baseline.categoryGoals[8]).toBeUndefined();

    // 3. （二）述职报告 -> 3.工作执行情况 knownProjectAliases
    const codes = baseline.knownProjectAliases.map((a) => a.canonicalCode);
    expect(codes).toEqual([
      '22超声',
      '医养康一体化',
      '23球管可靠性',
      '光子CT（PCCT）专题报告',
      '便携式一体化生命支持系统技术要求',
    ]);

    const aliasByCode = new Map(
      baseline.knownProjectAliases.map((a) => [a.canonicalCode, a]),
    );
    expect(aliasByCode.get('22超声')?.categoryId).toBe(1);
    expect(aliasByCode.get('22超声')?.snippet).toContain('申请专利1项');
    expect(aliasByCode.get('医养康一体化')?.categoryId).toBe(1);
    expect(aliasByCode.get('23球管可靠性')?.categoryId).toBe(1);
    expect(aliasByCode.get('光子CT（PCCT）专题报告')?.categoryId).toBe(3);
    expect(aliasByCode.get('光子CT（PCCT）专题报告')?.snippet).toContain('三级标题框架');
    expect(aliasByCode.get('便携式一体化生命支持系统技术要求')?.categoryId).toBe(7);
    expect(aliasByCode.get('便携式一体化生命支持系统技术要求')?.snippet).toContain('中船海神');

    // 4. （三）自我评价及努力方向 & （四）意见建议
    expect(baseline.selfEvaluationSample).toContain('本人执行任务中注重质量、节点与可追溯性');
    expect(baseline.effortDirectionsSample).toContain('进一步提升科研成果的“可发表/可转化”水平');
    expect(baseline.suggestionsSample).toBe(
      '建议在部门层面推进文档归档、知识检索、AI辅助等共性基础能力平台化，降低个人负担。',
    );

    // 5. Embedded media under word/media/
    expect(baseline.embeddedMediaCount).toBe(5);
  });

  it('supports ArrayBuffer input identically to Uint8Array', async () => {
    const buf = readFileSync(FIXTURE_PATH);
    const arrayBuffer = buf.buffer.slice(
      buf.byteOffset,
      buf.byteOffset + buf.byteLength,
    );

    const baseline = await parsePriorAnnualDocx(arrayBuffer);
    expect(baseline.year).toBe(2025);
    expect(baseline.employeeName).toBe('陈实');
    expect(baseline.embeddedMediaCount).toBe(5);
  });

  it('ignores <w:del> and <w:moveFrom> Track Changes while preserving <w:ins> and handling self-closing <w:del/> in pPr', async () => {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p>
            <w:pPr><w:rPr><w:del w:id="0" w:author="Reviewer"/></w:rPr></w:pPr>
            <w:r><w:t>仪综所</w:t></w:r>
            <w:del w:id="1" w:author="Reviewer"><w:r><w:delText>2024</w:delText></w:r></w:del>
            <w:ins w:id="2" w:author="Author"><w:r><w:t>2025</w:t></w:r></w:ins>
            <w:r><w:t>年度</w:t></w:r>
          </w:p>
          <w:p>
            <w:r><w:t>姓    名：</w:t></w:r>
            <w:del w:id="3"><w:r><w:delText>旧姓名</w:delText></w:r></w:del>
            <w:ins w:id="4"><w:r><w:t>李四</w:t></w:r></w:ins>
          </w:p>
          <w:p><w:r><w:t>部    门：智能制造室 &amp; 传感组</w:t></w:r></w:p>
          <w:p><w:r><w:t>技术职务：高级工程师</w:t></w:r></w:p>
          <w:tbl>
            <w:tr><w:tc><w:p><w:r><w:t>（一）2025年初确立的工作目标</w:t></w:r></w:p></w:tc></w:tr>
            <w:tr><w:tc>
              <w:p><w:r><w:t>1.全所和部门重点工作目标</w:t></w:r></w:p>
              <w:p>
                <w:del w:id="5"><w:r><w:t>已删除的旧目标文本；</w:t></w:r></w:del>
                <w:r><w:t>推进核心传感器攻关。</w:t></w:r>
              </w:p>
              <w:p><w:r><w:t>2.部门各项工作目标</w:t></w:r></w:p>
              <w:p><w:r><w:t>（1）纵向项目执行</w:t></w:r></w:p>
              <w:p>
                <w:r><w:t>完成【22传感器可靠性】年度指标</w:t></w:r>
                <w:del w:id="6"><w:r><w:delText>及旧指标</w:delText></w:r></w:del>
              </w:p>
            </w:tc></w:tr>
            <w:tr><w:tc><w:p><w:r><w:t>（二）述职报告</w:t></w:r></w:p></w:tc></w:tr>
            <w:tr><w:tc>
              <w:p><w:r><w:t>3.工作执行情况</w:t></w:r></w:p>
              <w:p><w:r><w:t>（1）纵向项目执行（60天）</w:t></w:r></w:p>
              <w:p>
                <w:del w:id="7"><w:r><w:delText>【已删除课题】不应出现。</w:delText></w:r></w:del>
              </w:p>
              <w:p>
                <w:moveFrom w:id="8"><w:r><w:delText>【已移走课题】不应出现。</w:delText></w:r></w:moveFrom>
              </w:p>
              <w:p><w:r><w:t>（1）【22超声】完成验收。</w:t></w:r></w:p>
              <w:p>
                <w:r><w:t>（2）</w:t></w:r>
                <w:ins w:id="9"><w:r><w:t>【22传感器可靠性】</w:t></w:r></w:ins>
                <w:r><w:t>完成中期测试[1]。</w:t></w:r>
              </w:p>
              <w:p><w:r><w:t>（7）标准化工作（10天）</w:t></w:r></w:p>
              <w:p><w:r><w:t>牵头起草《工业传感器可靠性通用规范》。</w:t></w:r></w:p>
            </w:tc></w:tr>
            <w:tr><w:tc>
              <w:p><w:r><w:t>（三）自我评价及努力方向</w:t></w:r></w:p>
              <w:p><w:r><w:t>1.自我评价</w:t></w:r></w:p>
              <w:p>
                <w:del w:id="10"><w:r><w:delText>草稿自评。</w:delText></w:r></w:del>
                <w:r><w:t>工作扎实严谨。</w:t></w:r>
              </w:p>
              <w:p><w:r><w:t>2.努力方向</w:t></w:r></w:p>
              <w:p><w:r><w:t>加强产学研协同。</w:t></w:r></w:p>
            </w:tc></w:tr>
            <w:tr><w:tc>
              <w:p><w:r><w:t>（四）对本部门及全所工作的意见建议</w:t></w:r></w:p>
              <w:p><w:r><w:t>加快算力底座建设。</w:t></w:r></w:p>
              <w:p><w:r><w:t>本人签字：</w:t></w:r></w:p>
            </w:tc></w:tr>
          </w:tbl>
        </w:body>
      </w:document>`;

    const zipBytes = await buildSyntheticDocx(xml, {
      'word/media/image1.png': new Uint8Array([137, 80, 78, 71]),
      'word/media/image2.jpeg': new Uint8Array([255, 216, 255]),
    });

    const res = await parsePriorAnnualDocx(zipBytes);

    expect(res.year).toBe(2025);
    expect(res.employeeName).toBe('李四');
    expect(res.department).toBe('智能制造室 & 传感组');
    expect(res.jobTitle).toBe('高级工程师');
    expect(res.annualGoalsOverview).toBe('推进核心传感器攻关。');
    expect(res.categoryGoals[1]).toBe('完成【22传感器可靠性】年度指标');

    expect(res.knownProjectAliases).toEqual([
      {
        canonicalCode: '22超声',
        categoryId: 1,
        snippet: '（1）【22超声】完成验收。',
      },
      {
        canonicalCode: '22传感器可靠性',
        categoryId: 1,
        snippet: '（2）【22传感器可靠性】完成中期测试[1]。',
      },
      {
        canonicalCode: '工业传感器可靠性通用规范',
        categoryId: 7,
        snippet: '牵头起草《工业传感器可靠性通用规范》。',
      },
    ]);

    expect(res.selfEvaluationSample).toBe('工作扎实严谨。');
    expect(res.effortDirectionsSample).toBe('加强产学研协同。');
    expect(res.suggestionsSample).toBe('加快算力底座建设。');
    expect(res.embeddedMediaCount).toBe(2);
  });

  it('handles 2-column cover tables, <w:br/> line breaks, numeric XML entities, and multi-marker lines', async () => {
    const xml = `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:tbl>
            <w:tr>
              <w:tc><w:p><w:r><w:t>姓  名</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>王&#x4E94;</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>部  门</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>功能安全室</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
          <w:p>
            <w:r><w:t>（二）述职报告</w:t><w:br/><w:t>3.工作执行情况</w:t><w:br/><w:t>（6）实验室与平台运维（30天）</w:t><w:br/><w:t>升级【ITEIWhisper】与[MDES数据平台]并归档《运维手册》。</w:t></w:r>
          </w:p>
        </w:body>
      </w:document>`;

    const zipBytes = await buildSyntheticDocx(xml);
    const res = await parsePriorAnnualDocx(zipBytes);

    expect(res.year).toBeNull();
    expect(res.employeeName).toBe('王五');
    expect(res.department).toBe('功能安全室');
    expect(res.knownProjectAliases.map((a) => [a.canonicalCode, a.categoryId])).toEqual([
      ['ITEIWhisper', 6],
      ['MDES数据平台', 6],
      ['运维手册', 6],
    ]);
  });

  it('returns safe empty baseline defaults for a minimal valid DOCX with empty body', async () => {
    const minimalXml = `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body><w:p/></w:body>
      </w:document>`;
    const zipBytes = await buildSyntheticDocx(minimalXml);

    const res = await parsePriorAnnualDocx(zipBytes);

    expect(res).toEqual({
      year: null,
      employeeName: '',
      department: '',
      jobTitle: '',
      annualGoalsOverview: '',
      categoryGoals: {},
      knownProjectAliases: [],
      embeddedMediaCount: 0,
    });
  });

  it('rejects cleanly on empty buffer, corrupt non-ZIP bytes, or ZIP missing word/document.xml', async () => {
    await expect(parsePriorAnnualDocx(new Uint8Array(0))).rejects.toThrow();
    await expect(parsePriorAnnualDocx(new ArrayBuffer(0))).rejects.toThrow();
    await expect(
      parsePriorAnnualDocx(new TextEncoder().encode('not-a-valid-zip-archive')),
    ).rejects.toThrow();

    const zipWithoutDocXml = new JSZip();
    zipWithoutDocXml.file('docProps/core.xml', '<cp:coreProperties/>');
    const badDocxBytes = await zipWithoutDocXml.generateAsync({ type: 'uint8array' });
    await expect(parsePriorAnnualDocx(badDocxBytes)).rejects.toThrow(/word\/document\.xml/i);
  });
});
