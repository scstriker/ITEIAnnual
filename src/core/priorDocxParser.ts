import JSZip from 'jszip';
import {
  ITEI_CATEGORIES,
  type ITEICategoryId,
  type PriorDocxBaseline,
} from './contract';

interface ParsedParagraph {
  text: string;
  inTable: boolean;
}

interface ParsedTable {
  rows: string[][][]; // rows -> cells -> non-empty paragraphs
}

interface OoxmlStructure {
  paragraphs: ParsedParagraph[];
  tables: ParsedTable[];
}

const SKIP_SUBTREE_LOCAL_TAGS = new Set([
  'del',
  'moveFrom',
  'delText',
  'instrText',
  'Fallback',
]);

const MEDIA_IMAGE_EXT_RE = /\.(?:png|jpe?g|gif|bmp|webp|svg|emf|wmf|tiff?)$/i;

const CATEGORY_NAME_PATTERNS: Record<ITEICategoryId, RegExp> = {
  1: /^纵向项目执行/,
  2: /^纵向项目申报/,
  3: /^横向项目执行/,
  4: /^横向项目策划/,
  5: /^政府支撑/,
  6: /^实验室[和与及]平台运维/,
  7: /^标准化工作/,
  8: /^其他/,
};

/**
 * Decode standard XML character entities and numeric character references.
 */
function decodeXmlEntities(raw: string): string {
  if (!raw.includes('&')) return raw;
  return raw.replace(
    /&(?:lt|gt|amp|quot|apos|#\d+|#x[0-9a-fA-F]+);/g,
    (entity) => {
      switch (entity) {
        case '&lt;':
          return '<';
        case '&gt;':
          return '>';
        case '&amp;':
          return '&';
        case '&quot;':
          return '"';
        case '&apos;':
          return "'";
        default: {
          if (entity.startsWith('&#x') || entity.startsWith('&#X')) {
            const code = Number.parseInt(entity.slice(3, -1), 16);
            return Number.isNaN(code) ? entity : String.fromCodePoint(code);
          }
          if (entity.startsWith('&#')) {
            const code = Number.parseInt(entity.slice(2, -1), 10);
            return Number.isNaN(code) ? entity : String.fromCodePoint(code);
          }
          return entity;
        }
      }
    },
  );
}

/**
 * Strip XML namespace prefix (e.g. "w:del" -> "del").
 */
function getLocalTagName(rawName: string): string {
  const colonIdx = rawName.indexOf(':');
  return colonIdx >= 0 ? rawName.slice(colonIdx + 1) : rawName;
}

/**
 * Find the matching closing '>' of an XML tag starting at `tagStart` ('<'),
 * respecting single- and double-quoted attribute values.
 */
function findTagEnd(xml: string, tagStart: number): number {
  let quote: string | null = null;
  for (let i = tagStart + 1; i < xml.length; i++) {
    const ch = xml[i];
    if (quote !== null) {
      if (ch === quote) {
        quote = null;
      }
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      return i;
    }
  }
  return -1;
}

/**
 * Pure-JS linear OOXML scanner that works identically in Browser, Node.js, and Workers.
 * Explicitly ignores <w:del>...</w:del> and <w:moveFrom>...</w:moveFrom> deleted Track Changes
 * while correctly handling self-closing <w:del .../> markers inside <w:pPr><w:rPr>.
 */
function extractOoxmlStructure(xml: string): OoxmlStructure {
  const paragraphs: ParsedParagraph[] = [];
  const tables: ParsedTable[] = [];

  const skipStack: string[] = [];
  const pStack: string[][] = [];
  const tableStack: Array<{
    rows: string[][][];
    currentRow: string[][] | null;
    currentCell: string[] | null;
  }> = [];

  let inTextDepth = 0;
  let cursor = 0;
  const len = xml.length;

  const commitParagraph = (rawText: string) => {
    const normalized = rawText.replace(/\r\n?/g, '\n');
    if (normalized.trim().length === 0) return;
    const inTable = tableStack.length > 0;
    paragraphs.push({ text: normalized, inTable });
    if (inTable) {
      const topTable = tableStack[tableStack.length - 1];
      if (topTable.currentCell !== null) {
        topTable.currentCell.push(normalized);
      }
    }
  };

  while (cursor < len) {
    const lt = xml.indexOf('<', cursor);
    if (lt < 0) {
      if (skipStack.length === 0 && inTextDepth > 0 && pStack.length > 0) {
        pStack[pStack.length - 1].push(decodeXmlEntities(xml.slice(cursor)));
      }
      break;
    }

    if (lt > cursor) {
      if (skipStack.length === 0 && inTextDepth > 0 && pStack.length > 0) {
        pStack[pStack.length - 1].push(
          decodeXmlEntities(xml.slice(cursor, lt)),
        );
      }
    }

    // XML comments <!-- ... -->
    if (xml.startsWith('<!--', lt)) {
      const commentEnd = xml.indexOf('-->', lt + 4);
      cursor = commentEnd >= 0 ? commentEnd + 3 : len;
      continue;
    }

    // CDATA sections <![CDATA[ ... ]]>
    if (xml.startsWith('<![CDATA[', lt)) {
      const cdataEnd = xml.indexOf(']]>', lt + 9);
      const content =
        cdataEnd >= 0 ? xml.slice(lt + 9, cdataEnd) : xml.slice(lt + 9);
      if (skipStack.length === 0 && inTextDepth > 0 && pStack.length > 0) {
        pStack[pStack.length - 1].push(content);
      }
      cursor = cdataEnd >= 0 ? cdataEnd + 3 : len;
      continue;
    }

    // Processing instructions <? ... ?> or declarations <!DOCTYPE ...>
    if (xml[lt + 1] === '?' || xml[lt + 1] === '!') {
      const declEnd = findTagEnd(xml, lt);
      cursor = declEnd >= 0 ? declEnd + 1 : len;
      continue;
    }

    const gt = findTagEnd(xml, lt);
    if (gt < 0) break;

    const tagInner = xml.slice(lt + 1, gt).trim();
    cursor = gt + 1;
    if (tagInner.length === 0) continue;

    const isClosing = tagInner.startsWith('/');
    const isSelfClosing = !isClosing && tagInner.endsWith('/');
    const nameSource = isClosing
      ? tagInner.slice(1).trim()
      : isSelfClosing
        ? tagInner.slice(0, -1).trim()
        : tagInner;

    const firstSpaceIdx = nameSource.search(/[\s/]/);
    const rawTagName =
      firstSpaceIdx >= 0 ? nameSource.slice(0, firstSpaceIdx) : nameSource;
    const localName = getLocalTagName(rawTagName);

    // Handle skipped revision / instruction subtrees
    if (skipStack.length > 0) {
      if (!isClosing && !isSelfClosing && SKIP_SUBTREE_LOCAL_TAGS.has(localName)) {
        skipStack.push(localName);
      } else if (
        isClosing &&
        skipStack[skipStack.length - 1] === localName
      ) {
        skipStack.pop();
      }
      continue;
    }

    if (SKIP_SUBTREE_LOCAL_TAGS.has(localName)) {
      if (!isClosing && !isSelfClosing) {
        skipStack.push(localName);
      }
      continue;
    }

    if (localName === 'tbl') {
      if (!isClosing && !isSelfClosing) {
        tableStack.push({ rows: [], currentRow: null, currentCell: null });
      } else if (isClosing && tableStack.length > 0) {
        const finished = tableStack.pop()!;
        tables.push({ rows: finished.rows });
      }
      continue;
    }

    if (localName === 'tr' && tableStack.length > 0) {
      const topTable = tableStack[tableStack.length - 1];
      if (!isClosing && !isSelfClosing) {
        const row: string[][] = [];
        topTable.rows.push(row);
        topTable.currentRow = row;
      } else if (isClosing) {
        topTable.currentRow = null;
      }
      continue;
    }

    if (localName === 'tc' && tableStack.length > 0) {
      const topTable = tableStack[tableStack.length - 1];
      if (!isClosing && !isSelfClosing) {
        const cell: string[] = [];
        if (topTable.currentRow !== null) {
          topTable.currentRow.push(cell);
        }
        topTable.currentCell = cell;
      } else if (isClosing) {
        topTable.currentCell = null;
      }
      continue;
    }

    if (localName === 'p') {
      if (!isClosing && !isSelfClosing) {
        pStack.push([]);
      } else if (isClosing && pStack.length > 0) {
        const parts = pStack.pop()!;
        commitParagraph(parts.join(''));
      }
      continue;
    }

    if (localName === 't') {
      if (!isClosing && !isSelfClosing) {
        inTextDepth++;
      } else if (isClosing && inTextDepth > 0) {
        inTextDepth--;
      }
      continue;
    }

    if (!isClosing && pStack.length > 0) {
      if (localName === 'tab') {
        pStack[pStack.length - 1].push('\t');
      } else if (localName === 'br' || localName === 'cr') {
        pStack[pStack.length - 1].push('\n');
      }
    }
  }

  // Flush any unclosed paragraphs in truncated XML documents
  while (pStack.length > 0) {
    const parts = pStack.pop()!;
    commitParagraph(parts.join(''));
  }
  while (tableStack.length > 0) {
    const finished = tableStack.pop()!;
    tables.push({ rows: finished.rows });
  }

  return { paragraphs, tables };
}

/**
 * Detect whether a paragraph is a category heading (1..8) matching official ITEI category names.
 * Distinguishes true category headings like "（1）纵向项目执行（71天）" from numbered sub-items
 * like "（1）【25传感】..." or "（1）支撑类：...".
 */
function matchCategoryHeading(
  line: string,
  maxCategory: 7 | 8 = 8,
): { categoryId: ITEICategoryId; trailingText: string } | null {
  const m =
    line.match(/^[（(]\s*([1-8])\s*[）)]\s*(.*)$/) ??
    line.match(/^([1-8])[\.、．]\s*(.*)$/);
  if (!m) return null;

  const num = Number(m[1]);
  if (num < 1 || num > maxCategory) return null;

  const categoryId = num as ITEICategoryId;
  const rest = m[2].trim();
  const namePattern = CATEGORY_NAME_PATTERNS[categoryId];
  const nameMatch = rest.match(namePattern);
  if (!nameMatch) return null;

  let afterName = rest.slice(nameMatch[0].length).trim();
  // Strip optional "(71天)" / "（25.5天）" workload suffix on execution headings
  afterName = afterName.replace(/^[（(]\s*[\d.]+\s*天\s*[）)]\s*/, '').trim();
  // Strip optional leading colon
  afterName = afterName.replace(/^[：:]\s*/, '').trim();

  return { categoryId, trailingText: afterName };
}

/**
 * Extract cover metadata (`year`, `employeeName`, `department`, `jobTitle`)
 * from cover paragraphs with fallback to key-value table cells.
 */
function extractCoverMetadata(structure: OoxmlStructure): {
  year: number | null;
  employeeName: string;
  department: string;
  jobTitle: string;
} {
  let year: number | null = null;
  let employeeName = '';
  let department = '';
  let jobTitle = '';

  for (const { text, inTable } of structure.paragraphs) {
    const trimmed = text.trim();
    if (!trimmed) continue;

    if (year === null) {
      const coverYearMatch =
        trimmed.match(/仪综所\s*(20\d{2})\s*年度/) ??
        (!inTable ? trimmed.match(/(20\d{2})\s*年度/) : null) ??
        trimmed.match(/^[（(]一[）)]\s*(20\d{2})\s*年初确立的工作目标/);
      if (coverYearMatch) {
        year = Number.parseInt(coverYearMatch[1], 10);
      }
    }

    if (!employeeName) {
      const m = trimmed.match(/^姓[\s\u3000]*名[\s\u3000]*[：:]\s*(.+)$/);
      if (m && m[1].trim()) {
        employeeName = m[1].trim();
      }
    }

    if (!department) {
      const m = trimmed.match(
        /^(?:部[\s\u3000]*门|所在部门)[\s\u3000]*[：:]\s*(.+)$/,
      );
      if (m && m[1].trim()) {
        department = m[1].trim();
      }
    }

    if (!jobTitle) {
      const m = trimmed.match(
        /^(?:技术职务|岗位职务|职[\s\u3000]*务|职[\s\u3000]*称)[\s\u3000]*[：:]\s*(.+)$/,
      );
      if (m && m[1].trim()) {
        jobTitle = m[1].trim();
      }
    }
  }

  // Fallback for 2-column label/value cover tables without colons
  if (!employeeName || !department || !jobTitle) {
    for (const table of structure.tables) {
      for (const row of table.rows) {
        for (let c = 0; c + 1 < row.length; c++) {
          const label = row[c].join('').replace(/[\s\u3000：:]/g, '');
          const val = row[c + 1].join(' ').trim();
          if (!val) continue;
          if (!employeeName && label === '姓名') {
            employeeName = val;
          } else if (!department && (label === '部门' || label === '所在部门')) {
            department = val;
          } else if (
            !jobTitle &&
            (label === '技术职务' || label === '职务' || label === '职称')
          ) {
            jobTitle = val;
          }
        }
      }
    }
  }

  return { year, employeeName, department, jobTitle };
}

type AssessmentSection =
  | 'none'
  | 'goals'
  | 'report'
  | 'self_eval'
  | 'suggestions'
  | 'ended';

/**
 * Partition Part 1 ("一、本人述职") paragraphs into the four standard ITEI assessment sections:
 * （一）年初确立的工作目标 / （二）述职报告 / （三）自我评价及努力方向 / （四）意见建议
 */
function partitionAssessmentSections(paragraphs: ParsedParagraph[]): {
  goalsLines: string[];
  reportLines: string[];
  selfEvalLines: string[];
  suggestionsLines: string[];
} {
  const goalsLines: string[] = [];
  const reportLines: string[] = [];
  const selfEvalLines: string[] = [];
  const suggestionsLines: string[] = [];

  let section: AssessmentSection = 'none';

  for (const { text } of paragraphs) {
    const lines = text
      .split('\n')
      .map((l) => l.trim())
      .filter((l) => l.length > 0);

    for (const line of lines) {
      if (
        /^本人签字[\s\u3000]*[：:]?/.test(line) ||
        /^二[\.、．\s]*考核结果/.test(line)
      ) {
        if (section !== 'none') {
          section = 'ended';
          break;
        }
      }

      if (/^[（(]一[）)].*工作目标/.test(line)) {
        section = 'goals';
        continue;
      }
      if (/^[（(]二[）)]\s*述职报告/.test(line)) {
        section = 'report';
        continue;
      }
      if (/^[（(]三[）)].*自我评价/.test(line)) {
        section = 'self_eval';
        continue;
      }
      if (/^[（(]四[）)].*意见建议/.test(line)) {
        section = 'suggestions';
        continue;
      }

      switch (section) {
        case 'goals':
          goalsLines.push(line);
          break;
        case 'report':
          reportLines.push(line);
          break;
        case 'self_eval':
          selfEvalLines.push(line);
          break;
        case 'suggestions':
          if (!/^年[\s\u3000]*月[\s\u3000]*日$/.test(line)) {
            suggestionsLines.push(line);
          }
          break;
        default:
          break;
      }
    }

    if (section === 'ended') break;
  }

  return { goalsLines, reportLines, selfEvalLines, suggestionsLines };
}

/**
 * Parse section （一）...年初确立的工作目标 into `annualGoalsOverview` and `categoryGoals` (1..7).
 */
function parseGoalsSection(goalsLines: string[]): {
  annualGoalsOverview: string;
  categoryGoals: Partial<Record<ITEICategoryId, string>>;
} {
  const overviewParts: string[] = [];
  const categoryBuckets = new Map<ITEICategoryId, string[]>();

  let mode: 'idle' | 'overview' | 'categories' = 'idle';
  let activeCategory: ITEICategoryId | null = null;

  const allowedGoalIds = new Set<ITEICategoryId>(
    ITEI_CATEGORIES.filter((c) => c.includedInAnnualGoals).map((c) => c.id),
  );

  for (const line of goalsLines) {
    const overviewHeading = line.match(
      /^1[\.、．\s]*全所和部门重点工作目标[：:]?\s*(.*)$/,
    );
    if (overviewHeading) {
      mode = 'overview';
      activeCategory = null;
      if (overviewHeading[1].trim()) {
        overviewParts.push(overviewHeading[1].trim());
      }
      continue;
    }

    if (/^2[\.、．\s]*部门各项工作目标/.test(line)) {
      mode = 'categories';
      activeCategory = null;
      continue;
    }

    const catHeading = matchCategoryHeading(line, 7);
    if (catHeading && allowedGoalIds.has(catHeading.categoryId)) {
      mode = 'categories';
      activeCategory = catHeading.categoryId;
      if (!categoryBuckets.has(activeCategory)) {
        categoryBuckets.set(activeCategory, []);
      }
      if (catHeading.trailingText) {
        categoryBuckets.get(activeCategory)!.push(catHeading.trailingText);
      }
      continue;
    }

    if (mode === 'overview') {
      overviewParts.push(line);
    } else if (mode === 'categories' && activeCategory !== null) {
      categoryBuckets.get(activeCategory)!.push(line);
    }
  }

  const categoryGoals: Partial<Record<ITEICategoryId, string>> = {};
  for (const [catId, bucket] of categoryBuckets.entries()) {
    categoryGoals[catId] = bucket.join('\n').trim();
  }

  return {
    annualGoalsOverview: overviewParts.join('\n').trim(),
    categoryGoals,
  };
}

/**
 * Parse section （二）述职报告 -> 3.工作执行情况 to extract `knownProjectAliases`
 * from 【...】, [...], and 《...》 markers under categories 1..8.
 */
function parseKnownProjectAliases(
  reportLines: string[],
): PriorDocxBaseline['knownProjectAliases'] {
  const aliases: PriorDocxBaseline['knownProjectAliases'] = [];
  const seenCodes = new Set<string>();

  let inExecutionSection = false;
  let activeCategory: ITEICategoryId | null = null;

  const extractMarkersFromLine = (
    line: string,
    categoryId: ITEICategoryId,
  ) => {
    const markerRe = /【([^【】\r\n]+)】|\[([^\[\]\r\n]+)\]|《([^《》\r\n]+)》/g;
    let match: RegExpExecArray | null;
    while ((match = markerRe.exec(line)) !== null) {
      const rawCode = (match[1] ?? match[2] ?? match[3] ?? '').trim();
      if (!rawCode || /^\d+$/.test(rawCode)) continue;
      if (seenCodes.has(rawCode)) continue;
      seenCodes.add(rawCode);
      aliases.push({
        canonicalCode: rawCode,
        categoryId,
        snippet: line.trim(),
      });
    }
  };

  for (const line of reportLines) {
    if (/^3[\.、．\s]*工作执行情况/.test(line)) {
      inExecutionSection = true;
      activeCategory = null;
      continue;
    }

    // Stop if another top-level numbered sub-section (e.g. "4.xxx") starts after 3.工作执行情况
    if (inExecutionSection && /^[4-9][\.、．]\s*\S/.test(line)) {
      const maybeCat = matchCategoryHeading(line, 8);
      if (!maybeCat) {
        inExecutionSection = false;
        activeCategory = null;
        continue;
      }
    }

    const catHeading = matchCategoryHeading(line, 8);
    if (catHeading) {
      inExecutionSection = true;
      activeCategory = catHeading.categoryId;
      if (catHeading.trailingText) {
        extractMarkersFromLine(catHeading.trailingText, activeCategory);
      }
      continue;
    }

    if (inExecutionSection && activeCategory !== null) {
      extractMarkersFromLine(line, activeCategory);
    }
  }

  return aliases;
}

/**
 * Parse section （三）自我评价及努力方向 into `selfEvaluationSample` and `effortDirectionsSample`.
 */
function parseSelfEvalAndEffort(selfEvalLines: string[]): {
  selfEvaluationSample?: string;
  effortDirectionsSample?: string;
} {
  const selfEvalParts: string[] = [];
  const effortParts: string[] = [];
  let mode: 'self' | 'effort' = 'self';

  for (const line of selfEvalLines) {
    const selfHeading = line.match(
      /^(?:1[\.、．\s]*)?自我评价[：:]?\s*(.*)$/,
    );
    if (selfHeading) {
      mode = 'self';
      if (selfHeading[1].trim()) {
        selfEvalParts.push(selfHeading[1].trim());
      }
      continue;
    }

    const effortHeading = line.match(
      /^(?:2[\.、．\s]*)?(?:今后)?努力方向[：:]?\s*(.*)$/,
    );
    if (effortHeading) {
      mode = 'effort';
      if (effortHeading[1].trim()) {
        effortParts.push(effortHeading[1].trim());
      }
      continue;
    }

    if (mode === 'self') {
      selfEvalParts.push(line);
    } else {
      effortParts.push(line);
    }
  }

  const selfText = selfEvalParts.join('\n').trim();
  const effortText = effortParts.join('\n').trim();

  return {
    ...(selfText ? { selfEvaluationSample: selfText } : {}),
    ...(effortText ? { effortDirectionsSample: effortText } : {}),
  };
}

/**
 * Parse an uploaded prior-year ITEI annual assessment `.docx` (`《仪综所年度考核表》`)
 * into a structured `PriorDocxBaseline` in both Browser and Node.js runtimes.
 */
export async function parsePriorAnnualDocx(
  buffer: ArrayBuffer | Uint8Array,
): Promise<PriorDocxBaseline> {
  const byteLength =
    buffer instanceof Uint8Array ? buffer.byteLength : buffer?.byteLength ?? 0;
  if (byteLength === 0) {
    throw new Error('Invalid DOCX buffer: empty input');
  }

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    throw new Error(`Invalid DOCX archive: ${detail}`);
  }

  const docXmlEntry =
    zip.file('word/document.xml') ??
    zip.file(/^word\/document\.xml$/i)[0] ??
    null;
  if (!docXmlEntry) {
    throw new Error('Invalid DOCX archive: missing word/document.xml');
  }

  const documentXml = await docXmlEntry.async('string');

  let embeddedMediaCount = 0;
  for (const [relativePath, entry] of Object.entries(zip.files)) {
    if (entry.dir || relativePath.endsWith('/')) continue;
    const normalizedPath = relativePath.replace(/\\/g, '/');
    if (
      /^word\/media\/[^/]+$/i.test(normalizedPath) &&
      MEDIA_IMAGE_EXT_RE.test(normalizedPath)
    ) {
      embeddedMediaCount++;
    }
  }

  const structure = extractOoxmlStructure(documentXml);
  const { year, employeeName, department, jobTitle } =
    extractCoverMetadata(structure);

  const { goalsLines, reportLines, selfEvalLines, suggestionsLines } =
    partitionAssessmentSections(structure.paragraphs);

  const { annualGoalsOverview, categoryGoals } = parseGoalsSection(goalsLines);
  const knownProjectAliases = parseKnownProjectAliases(reportLines);
  const { selfEvaluationSample, effortDirectionsSample } =
    parseSelfEvalAndEffort(selfEvalLines);

  const suggestionsText = suggestionsLines.join('\n').trim();

  return {
    year,
    employeeName,
    department,
    jobTitle,
    annualGoalsOverview,
    categoryGoals,
    knownProjectAliases,
    ...(selfEvaluationSample ? { selfEvaluationSample } : {}),
    ...(effortDirectionsSample ? { effortDirectionsSample } : {}),
    ...(suggestionsText ? { suggestionsSample: suggestionsText } : {}),
    embeddedMediaCount,
  };
}
