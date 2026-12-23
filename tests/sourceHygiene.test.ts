import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';
import {
  BUSINESS_HIGHLIGHT_BOX,
  BUSINESS_RESERVED_WHITE_ZONE,
  PPT_BRAND_COLORS,
  type SlideSpec,
} from '../src/core/contract';
import { SlideDeckCanvas, pickDiscreteClass } from '../src/ui/SlideDeckCanvas';

const TEST_DIR = path.dirname(fileURLToPath(import.meta.url));
const ROOT_DIR = path.resolve(TEST_DIR, '..');
const SRC_DIR = path.join(ROOT_DIR, 'src');
const INDEX_HTML_PATH = path.join(ROOT_DIR, 'index.html');
const SLIDE_DECK_CSS_PATH = path.join(SRC_DIR, 'styles', 'slideDeck.css');
const SLIDE_DECK_TSX_PATH = path.join(SRC_DIR, 'ui', 'SlideDeckCanvas.tsx');

/** 敏感样本词（Unicode 转义存储，避免测试源码本身触发静态grep误报） */
const FORBIDDEN_SAMPLE_TERMS = [
  '\u9648\u5b9e', // 真实样本姓名
  '23\u7403\u7ba1', // 指定课题名 1
  '22\u8d85\u58f0', // 指定课题名 2
  '\u5149\u5b50CT\uff08PCCT\uff09\u4e13\u9898\u62a5\u544a', // 指定课题名 3
];

/** Batch 1-4 核心与新增目录（严格零例外门禁） */
const STRICT_RELATIVE_PREFIXES = [
  'src/core/',
  'src/state/',
  'src/exporters/',
  'src/ui/SlideDeckCanvas.tsx',
  'src/styles/slideDeck.css',
  'index.html',
];

/**
 * 已知待 Batch 5 迁移替换的旧文件清单（当前基线若命中违规会显式记录，不得新增违规）。
 * Batch 6 目标：清空此清单，实现 src/ 全目录零例外通过。
 */
const LEGACY_BATCH5_ALLOWLIST: Record<string, string[]> = {};

const EMOJI_RE = /\p{Extended_Pictographic}/gu;

function walkSourceFiles(dir: string): string[] {
  const results: string[] = [];
  if (!fs.existsSync(dir)) return results;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const fullPath = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      results.push(...walkSourceFiles(fullPath));
      continue;
    }
    if (/\.(ts|tsx|css)$/i.test(entry.name)) {
      results.push(fullPath);
    }
  }
  return results.sort();
}

function toRelPosix(absPath: string): string {
  return path.relative(ROOT_DIR, absPath).replace(/\\/g, '/');
}

function isStrictScopeFile(relPath: string): boolean {
  return STRICT_RELATIVE_PREFIXES.some((prefix) =>
    prefix.endsWith('/') ? relPath.startsWith(prefix) : relPath === prefix,
  );
}

/**
 * 判定某一行是否为解析/清洗正则定义行（§8.5 V01：解析、清洗正则可识别 ！ 与 Emoji）
 */
function isRegexOrSanitizerLine(line: string): boolean {
  const trimmed = line.trim();
  // 排除 JSX 闭合标签干扰（例如 <span>A / B！</span>）
  if (/<\/?[a-zA-Z]/.test(trimmed)) return false;
  const hasRegexLiteral = /\/[^/\n]*[！!][^/\n]*\/[gimsuyd]*/.test(trimmed);
  const hasRegExpCtor = /\bnew\s+RegExp\s*\(/.test(trimmed);
  const hasNamedRegexConst = /\b[A-Z0-9_]*RE\s*=\s*\//.test(trimmed);
  return hasRegexLiteral || hasRegExpCtor || hasNamedRegexConst;
}

/**
 * 剔除行内与块级注释后检测 UI 可见文案（注意：敏感词检查对“含注释”的原始全文执行）
 */
function stripCommentsPreservingLines(content: string): string[] {
  const withoutBlockComments = content.replace(/\/\*[\s\S]*?\*\//g, (match) =>
    match.replace(/[^\n]/g, ' '),
  );
  return withoutBlockComments.split(/\r?\n/).map((line) => {
    const trimmed = line.trim();
    if (trimmed.startsWith('//') || trimmed.startsWith('*')) return '';
    return line.replace(/(^|\s)\/\/.*$/, '');
  });
}

function collectCssDefinedClasses(cssText: string): Set<string> {
  const classes = new Set<string>();
  const re = /\.([a-zA-Z_-][a-zA-Z0-9_-]*)/g;
  let match: RegExpExecArray | null;
  while ((match = re.exec(cssText)) !== null) {
    classes.add(match[1]);
  }
  return classes;
}

function createSampleBusinessSlide(): SlideSpec {
  return {
    slideId: 'slide-biz-3',
    slideNumber: 3,
    pageType: 'business_detail',
    sectionCode: '三',
    sectionTitle: '重点业务执行情况',
    categoryId: 1,
    isContinuationPage: false,
    useCoverBackground: false,
    reservedWhiteZone: { ...BUSINESS_RESERVED_WHITE_ZONE },
    textBlocks: [
      {
        blockId: 'blk-header-3',
        role: 'header_title',
        text: '三、（1）纵向项目执行',
        lines: ['三、（1）纵向项目执行'],
        rect: { xIn: 0.52, yIn: 0.3, wIn: 10.5, hIn: 0.55 },
        fontPt: 28,
        lineHeightPt: 34,
        bold: true,
        colorHex: PPT_BRAND_COLORS.navy,
        align: 'left',
        valign: 'middle',
      },
      {
        blockId: 'blk-conc-3',
        role: 'conclusion',
        text: '本类核定投入 42.5 天，覆盖 1-10 月，推进 2 项核心课题。',
        lines: ['本类核定投入 42.5 天，覆盖 1-10 月，推进 2 项核心课题。'],
        rect: { xIn: 0.52, yIn: 1.15, wIn: 12.28, hIn: 0.5 },
        fontPt: 22,
        lineHeightPt: 28,
        bold: true,
        colorHex: PPT_BRAND_COLORS.focalRed,
        align: 'left',
        valign: 'middle',
        sourceSegmentId: 'seg-cat1-intro',
        sourceRange: { start: 0, end: 29 },
      },
      {
        blockId: 'blk-hl-3',
        role: 'highlight',
        text: '阶段亮点：完成核心指标体系评审与多轮联合验证。',
        lines: ['阶段亮点：完成核心指标体系评审与多轮联合验证。'],
        rect: { ...BUSINESS_HIGHLIGHT_BOX },
        fontPt: 18,
        lineHeightPt: 24,
        bold: false,
        colorHex: PPT_BRAND_COLORS.outputOrange,
        align: 'left',
        valign: 'top',
        fillHex: PPT_BRAND_COLORS.surfaceAlt,
        borderHex: PPT_BRAND_COLORS.skyLine,
        borderPt: 1,
        sourceSegmentId: 'seg-proj-alpha',
        sourceRange: { start: 0, end: 22 },
      },
      {
        blockId: 'blk-footer-3',
        role: 'footer',
        text: '机械工业仪器仪表综合技术经济研究所 · 年度工作总结',
        lines: ['机械工业仪器仪表综合技术经济研究所 · 年度工作总结'],
        rect: { xIn: 0.52, yIn: 6.9, wIn: 6.14, hIn: 0.35 },
        fontPt: 10,
        lineHeightPt: 14,
        colorHex: PPT_BRAND_COLORS.subtle,
        align: 'left',
        valign: 'middle',
      },
      {
        blockId: 'blk-pg-3',
        role: 'page_number',
        text: '3',
        lines: ['3'],
        rect: { xIn: 12.2, yIn: 6.9, wIn: 0.6, hIn: 0.35 },
        fontPt: 10,
        lineHeightPt: 14,
        colorHex: PPT_BRAND_COLORS.muted,
        align: 'right',
        valign: 'middle',
      },
    ],
    tables: [
      {
        tableId: 'tbl-biz-3',
        rect: { xIn: 0.52, yIn: 1.75, wIn: 12.28, hIn: 2.35 },
        colWidthsIn: [2.2, 6.78, 1.9, 1.4],
        borderHex: PPT_BRAND_COLORS.border,
        borderPt: 1,
        paddingXIn: 0.1,
        paddingYIn: 0.06,
        rows: [
          {
            rowId: 'row-h-3',
            rowHeightIn: 0.42,
            isHeader: true,
            cells: [
              {
                text: '项目',
                lines: ['项目'],
                fontPt: 14,
                lineHeightPt: 18,
                bold: true,
                colorHex: PPT_BRAND_COLORS.surface,
                fillHex: PPT_BRAND_COLORS.tableHeader,
                align: 'center',
                valign: 'middle',
              },
              {
                text: '主要推进工作',
                lines: ['主要推进工作'],
                fontPt: 14,
                lineHeightPt: 18,
                bold: true,
                colorHex: PPT_BRAND_COLORS.surface,
                fillHex: PPT_BRAND_COLORS.tableHeader,
                align: 'left',
                valign: 'middle',
              },
              {
                text: '阶段状态',
                lines: ['阶段状态'],
                fontPt: 14,
                lineHeightPt: 18,
                bold: true,
                colorHex: PPT_BRAND_COLORS.surface,
                fillHex: PPT_BRAND_COLORS.tableHeader,
                align: 'center',
                valign: 'middle',
              },
              {
                text: '核定工时',
                lines: ['核定工时'],
                fontPt: 14,
                lineHeightPt: 18,
                bold: true,
                colorHex: PPT_BRAND_COLORS.surface,
                fillHex: PPT_BRAND_COLORS.tableHeader,
                align: 'right',
                valign: 'middle',
              },
            ],
          },
          {
            rowId: 'row-b-3-1',
            rowHeightIn: 0.85,
            isHeader: false,
            sourceSegmentId: 'seg-proj-alpha',
            cells: [
              {
                text: '示例课题甲',
                lines: ['示例课题甲'],
                fontPt: 14,
                lineHeightPt: 18,
                bold: true,
                colorHex: PPT_BRAND_COLORS.navy,
                align: 'left',
                valign: 'top',
                sourceSegmentId: 'seg-proj-alpha',
              },
              {
                text: '1）完成需求梳理与方案评审。\n2）开展可靠性指标验证测试。',
                lines: ['1）完成需求梳理与方案评审。', '2）开展可靠性指标验证测试。'],
                fontPt: 14,
                lineHeightPt: 18,
                colorHex: PPT_BRAND_COLORS.ink,
                align: 'left',
                valign: 'top',
                sourceSegmentId: 'seg-proj-alpha',
                sourceClauseIds: ['cl-alpha-1', 'cl-alpha-2'],
              },
              {
                text: '测试验证',
                lines: ['测试验证'],
                fontPt: 14,
                lineHeightPt: 18,
                colorHex: PPT_BRAND_COLORS.tocAccent,
                align: 'center',
                valign: 'middle',
                sourceSegmentId: 'seg-proj-alpha',
              },
              {
                text: '26.5 天',
                lines: ['26.5 天'],
                fontPt: 14,
                lineHeightPt: 18,
                bold: true,
                colorHex: PPT_BRAND_COLORS.focalRed,
                align: 'right',
                valign: 'middle',
                sourceSegmentId: 'seg-proj-alpha',
              },
            ],
          },
        ],
      },
    ],
    lines: [
      {
        lineId: 'line-top-3',
        rect: { xIn: 0.52, yIn: 0.95, wIn: 12.28, hIn: 0.03 },
        colorHex: PPT_BRAND_COLORS.skyLine,
      },
    ],
    contentRanges: [
      {
        segmentId: 'seg-proj-alpha',
        categoryId: 1,
        start: 0,
        end: 27,
        totalLength: 27,
        isContinuation: false,
      },
    ],
  };
}

describe('V01 生产源码卫生与 CSP 静态扫描', () => {
  const allTargets = [...walkSourceFiles(SRC_DIR), INDEX_HTML_PATH];

  it('递归覆盖 src/ 下全部 .ts/.tsx/.css 以及 index.html（含新增 SlideDeck 文件）', () => {
    const rels = allTargets.map(toRelPosix);
    expect(rels.length).toBeGreaterThan(20);
    expect(rels).toContain('index.html');
    expect(rels).toContain('src/styles/slideDeck.css');
    expect(rels).toContain('src/ui/SlideDeckCanvas.tsx');
  });

  it('生产源码（含注释）不含真实样本姓名与指定敏感课题名', () => {
    const violations: string[] = [];
    for (const file of allTargets) {
      const rel = toRelPosix(file);
      const raw = fs.readFileSync(file, 'utf8');
      const lines = raw.split(/\r?\n/);
      lines.forEach((line, idx) => {
        for (const term of FORBIDDEN_SAMPLE_TERMS) {
          if (line.includes(term)) {
            violations.push(`${rel}:${idx + 1} 含敏感样本词`);
          }
        }
      });
    }
    expect(violations).toEqual([]);
  });

  it('UI 可见文案不含 Emoji 与全角感叹号（剔除解析/清洗正则定义行）', () => {
    const strictViolations: string[] = [];
    const legacyHits: string[] = [];

    for (const file of allTargets) {
      const rel = toRelPosix(file);
      const raw = fs.readFileSync(file, 'utf8');
      const lines = stripCommentsPreservingLines(raw);
      lines.forEach((line, idx) => {
        if (!line) return;
        if (isRegexOrSanitizerLine(line)) return;

        EMOJI_RE.lastIndex = 0;
        const hasEmoji = EMOJI_RE.test(line);
        const hasFullWidthExcl = line.includes('\uff01');
        if (!hasEmoji && !hasFullWidthExcl) return;

        const reason = hasEmoji ? 'Emoji' : '全角感叹号';
        const entry = `${rel}:${idx + 1} 含${reason}`;
        if (isStrictScopeFile(rel) || !LEGACY_BATCH5_ALLOWLIST[rel]) {
          strictViolations.push(entry);
        } else {
          legacyHits.push(entry);
        }
      });
    }

    if (legacyHits.length > 0) {
      // 保留显式记录供 Batch 5 清理跟踪
      console.info('[V01 legacy tracked]', legacyHits);
    }
    expect(strictViolations).toEqual([]);
  });

  it('TS/TSX 生产源码不含内联 style、insertRule、cssText 或动态创建 style 标签', () => {
    const strictViolations: string[] = [];
    const codeFiles = allTargets.filter((f) => /\.(ts|tsx|html)$/i.test(f));

    for (const file of codeFiles) {
      const rel = toRelPosix(file);
      const raw = fs.readFileSync(file, 'utf8');
      const lines = stripCommentsPreservingLines(raw);
      lines.forEach((line, idx) => {
        if (!line) return;
        const checks: Array<[boolean, string]> = [
          [/\bstyle\s*=\s*\{/.test(line), 'JSX style={...}'],
          [/\bstyle\s*=\s*["']/.test(line), 'style="" 内联属性'],
          [/\binsertRule\s*\(/.test(line), 'CSSStyleSheet.insertRule('],
          [/\.cssText\b/.test(line), '.cssText 动态样式写入'],
          [/\bcreateElement\(\s*['"]style['"]\s*\)/.test(line), "createElement('style') 动态样式标签"],
          [/\bsetAttribute\(\s*['"]style['"]/.test(line), "setAttribute('style', ...) 动态内联样式"],
        ];
        for (const [hit, label] of checks) {
          if (!hit) continue;
          const entry = `${rel}:${idx + 1} 违规使用 ${label}`;
          if (isStrictScopeFile(rel) || !LEGACY_BATCH5_ALLOWLIST[rel]) {
            strictViolations.push(entry);
          }
        }
      });
    }

    expect(strictViolations).toEqual([]);
  });

  it('CSS 生产源码不含 cqh 单位与外部 http(s):// 字体/CDN URL', () => {
    const violations: string[] = [];
    const cssFiles = allTargets.filter((f) => /\.css$/i.test(f));

    for (const file of cssFiles) {
      const rel = toRelPosix(file);
      const raw = fs.readFileSync(file, 'utf8');
      const lines = raw.split(/\r?\n/);
      lines.forEach((line, idx) => {
        if (/\bcqh\b/i.test(line)) {
          violations.push(`${rel}:${idx + 1} 禁止出现 cqh 单位`);
        }
        if (/https?:\/\//i.test(line)) {
          violations.push(`${rel}:${idx + 1} 禁止外部 http(s) 资源 URL`);
        }
      });
    }

    expect(violations).toEqual([]);
  });
});

describe('SlideDeck Preview CSS 与零内联样式渲染契约', () => {
  it('slideDeck.css 声明 container-type: inline-size、16/9、@supports 回退与独立白底禁入区', () => {
    expect(fs.existsSync(SLIDE_DECK_CSS_PATH)).toBe(true);
    const css = fs.readFileSync(SLIDE_DECK_CSS_PATH, 'utf8');

    expect(css).toContain('.itei-ppt-stage');
    expect(css).toMatch(/container-type\s*:\s*inline-size/);
    expect(css).toMatch(/aspect-ratio\s*:\s*16\s*\/\s*9/);
    expect(css).toMatch(/@supports\s+not\s*\(\s*container-type\s*:\s*inline-size\s*\)/);
    expect(css).toContain('cqw');
    expect(css).not.toMatch(/\bcqh\b/i);

    // 关键基准换算：1 in = 7.5 cqw，24 pt = 2.5 cqw
    expect(css).toContain('2.5cqw');
    expect(css).toContain('51.75cqw');
    expect(css).toContain('32.7cqw');
    expect(css).toContain('44.25cqw');
    expect(css).toContain('17.25cqw');

    // 右下纯白禁入区独立于深色主题令牌
    const reservedMatch = css.match(/\.itei-ppt-reserved-white\s*\{([^}]*)\}/);
    expect(reservedMatch).not.toBeNull();
    expect(reservedMatch?.[1] ?? '').toMatch(/#ffffff/i);
    expect(reservedMatch?.[1] ?? '').not.toMatch(/var\(--/);

    // 缩略图模式样式
    expect(css).toContain('.itei-ppt-thumb');
  });

  it('pickDiscreteClass 严格向上取整到可用档位并生成外部 CSS 类名', () => {
    const steps = [0, 10, 20, 50, 52, 100];
    expect(pickDiscreteClass(0, steps, 'p-x')).toBe('p-x-0');
    expect(pickDiscreteClass(0.51, steps, 'p-x')).toBe('p-x-52');
    expect(pickDiscreteClass(0.52, steps, 'p-x')).toBe('p-x-52');
    expect(pickDiscreteClass(0.21, steps, 'p-x')).toBe('p-x-50');
    expect(pickDiscreteClass(2.5, steps, 'p-x')).toBe('p-x-100');
    expect(pickDiscreteClass(-0.3, steps, 'p-x')).toBe('p-x-0');
  });

  it('SlideDeckCanvas 输出零内联 style、保留纯白禁入区与溯源标注，且所有类均存在于 slideDeck.css', () => {
    expect(fs.existsSync(SLIDE_DECK_TSX_PATH)).toBe(true);
    const css = fs.readFileSync(SLIDE_DECK_CSS_PATH, 'utf8');
    const definedClasses = collectCssDefinedClasses(css);

    const slide = createSampleBusinessSlide();
    const html = renderToStaticMarkup(
      React.createElement(SlideDeckCanvas, { slide, mode: 'stage' }),
    );

    // 严禁任何内联 style 属性
    expect(html).not.toMatch(/\bstyle=/i);

    // 可访问语义标签
    expect(html).toContain('role="region"');
    expect(html).toContain('aria-label="第 3 页：重点业务"');

    // 纯白禁入区显式标记
    expect(html).toContain('data-reserved-white-zone="true"');
    expect(html).toContain('itei-ppt-reserved-white');

    // 溯源标识与原生表格结构
    expect(html).toContain('data-slide-block-id="blk-conc-3"');
    expect(html).toContain('data-source-segment-id="seg-proj-alpha"');
    expect(html).toContain('<table');
    expect(html).toContain('<thead>');
    expect(html).toContain('<tbody>');
    expect(html).toContain('1）完成需求梳理与方案评审。');
    expect(html).toContain('2）开展可靠性指标验证测试。');

    // 校验所有渲染出的 p-* 和 itei-ppt-* class 均在 slideDeck.css 中有定义
    const missingClasses: string[] = [];
    const classAttrRe = /class="([^"]+)"/g;
    let m: RegExpExecArray | null;
    while ((m = classAttrRe.exec(html)) !== null) {
      for (const token of m[1].split(/\s+/)) {
        if (!token) continue;
        if (token.startsWith('p-') || token.startsWith('itei-ppt-')) {
          if (!definedClasses.has(token)) {
            missingClasses.push(token);
          }
        }
      }
    }
    expect([...new Set(missingClasses)]).toEqual([]);

    // 缩略图模式同样零内联样式并包含缩略图类
    const thumbHtml = renderToStaticMarkup(
      React.createElement(SlideDeckCanvas, { slide, mode: 'thumbnail' }),
    );
    expect(thumbHtml).not.toMatch(/\bstyle=/i);
    expect(thumbHtml).toContain('itei-ppt-thumb');
  });

  it('B1/M1/M2: 重点业务表无硬编码裁切、@supports not 回退完整、离散取整不越过 4.36in 且封面无顶栏条', async () => {
    const css = fs.readFileSync(SLIDE_DECK_CSS_PATH, 'utf8');

    // B1: .itei-ppt-biz-table 不得硬编码 max-height 或 top 覆盖 SlideSpec 坐标，表格容器不得用 overflow:hidden 掩盖裁切
    const bizTableBlock = css.match(/\.itei-ppt-biz-table\s*\{([^}]*)\}/)?.[1] ?? '';
    expect(bizTableBlock).not.toMatch(/\bmax-height\s*:/i);
    expect(bizTableBlock).not.toMatch(/\btop\s*:/i);
    const tableWrapBlock = css.match(/\.itei-ppt-table-wrap\s*\{([^}]*)\}/)?.[1] ?? '';
    expect(tableWrapBlock).not.toMatch(/overflow\s*:\s*hidden/i);

    // M1: @supports not 回退块必须覆盖全部 p-row-h-* / itei-ppt-cell-pad-x-* / itei-ppt-cell-pad-y-* / p-bdw-* 档位
    const supportsMatch = css.match(/@supports\s+not\s*\(\s*container-type\s*:\s*inline-size\s*\)\s*\{([\s\S]*)\}\s*$/);
    expect(supportsMatch).not.toBeNull();
    const fallbackCss = supportsMatch?.[1] ?? '';
    const fallbackClasses = collectCssDefinedClasses(fallbackCss);
    const {
      SLIDE_ROW_H_STEPS_IN100,
      SLIDE_PAD_X_STEPS_IN100,
      SLIDE_PAD_Y_STEPS_IN100,
      SLIDE_BORDER_W_STEPS_PT,
    } = await import('../src/ui/SlideDeckCanvas');
    const missingFallback: string[] = [];
    for (const v of SLIDE_ROW_H_STEPS_IN100) {
      if (!fallbackClasses.has(`p-row-h-${v}`)) missingFallback.push(`p-row-h-${v}`);
    }
    for (const v of SLIDE_PAD_X_STEPS_IN100) {
      if (!fallbackClasses.has(`itei-ppt-cell-pad-x-${v}`)) missingFallback.push(`itei-ppt-cell-pad-x-${v}`);
    }
    for (const v of SLIDE_PAD_Y_STEPS_IN100) {
      if (!fallbackClasses.has(`itei-ppt-cell-pad-y-${v}`)) missingFallback.push(`itei-ppt-cell-pad-y-${v}`);
    }
    for (const v of SLIDE_BORDER_W_STEPS_PT) {
      if (!fallbackClasses.has(`p-bdw-${v}`)) missingFallback.push(`p-bdw-${v}`);
    }
    expect(missingFallback).toEqual([]);

    // B1 真实预览几何核验：packed SlideSpec 渲染到 CSS 离散档位后，tableTop + sum(rowH) <= 4.36 in
    const { SLIDE_Y_STEPS_IN100 } = await import('../src/ui/SlideDeckCanvas');
    const snapUp = (valIn: number, steps: number[]): number => {
      const target = Math.max(0, Math.ceil(valIn * 100 - 1e-9));
      for (const s of steps) {
        if (s >= target) return s / 100;
      }
      return steps[steps.length - 1] / 100;
    };
    // 审计报告复现反例：y=1.61 + header 0.3442 + 6行 1.6171 + 2×0.3532 = 4.2776 in
    const snappedBottom =
      snapUp(1.61, SLIDE_Y_STEPS_IN100) +
      snapUp(0.3442, SLIDE_ROW_H_STEPS_IN100) +
      snapUp(1.6171, SLIDE_ROW_H_STEPS_IN100) +
      snapUp(0.3532, SLIDE_ROW_H_STEPS_IN100) +
      snapUp(0.3532, SLIDE_ROW_H_STEPS_IN100);
    expect(snappedBottom).toBeLessThanOrEqual(4.36);

    // M2: 封面无 coverBackgroundUrl 时不渲染内容页顶栏深蓝/天蓝条
    const coverSlide: SlideSpec = {
      ...createSampleBusinessSlide(),
      slideId: 'slide-cover-test',
      slideNumber: 1,
      pageType: 'cover',
      useCoverBackground: true,
      reservedWhiteZone: undefined,
      tables: [],
    };
    const coverHtml = renderToStaticMarkup(
      React.createElement(SlideDeckCanvas, { slide: coverSlide, mode: 'stage' }),
    );
    expect(coverHtml).not.toContain('itei-ppt-master-topbar');
    expect(coverHtml).not.toContain('itei-ppt-master-accent');
  });
});
