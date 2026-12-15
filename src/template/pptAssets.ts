/**
 * 跨运行时（Vite 浏览器构建 & Node.js Vitest / CLI）加载仪综所 16:9 PPT 母版背景资产
 */

let cachedAssets: { coverDataUrl: string; contentDataUrl: string } | null = null;

function cleanBase64(raw: string): string {
  return raw.replace(/^\uFEFF/, '').replace(/\s+/g, '').trim();
}

function formatDataUrl(b64: string, mime = 'image/jpeg'): string {
  if (b64.startsWith('data:image/')) return b64;
  if (b64.startsWith('image/')) return `data:${b64}`;
  return `data:${mime};base64,${b64}`;
}

export async function loadIteiPptBackgrounds(): Promise<{
  coverDataUrl: string;
  contentDataUrl: string;
}> {
  if (cachedAssets) return cachedAssets;

  // 优先尝试在 Node.js 环境直接从本地模板文件读取（兼容 Vitest 与 CLI 生成脚本）
  if (typeof process !== 'undefined' && process.versions?.node) {
    try {
      const fs = await import('node:fs/promises');
      const path = await import('node:path');
      const { fileURLToPath } = await import('node:url');
      const dir = path.dirname(fileURLToPath(import.meta.url));
      const [coverRaw, contentRaw] = await Promise.all([
        fs.readFile(path.join(dir, 'bg-cover.base64'), 'utf8'),
        fs.readFile(path.join(dir, 'bg-content.base64'), 'utf8'),
      ]);
      cachedAssets = {
        coverDataUrl: formatDataUrl(cleanBase64(coverRaw)),
        contentDataUrl: formatDataUrl(cleanBase64(contentRaw)),
      };
      return cachedAssets;
    } catch {
      // 回退至 Vite ?raw 动态导入
    }
  }

  const [coverMod, contentMod] = await Promise.all([
    import('./bg-cover.base64?raw'),
    import('./bg-content.base64?raw'),
  ]);
  cachedAssets = {
    coverDataUrl: formatDataUrl(cleanBase64(coverMod.default)),
    contentDataUrl: formatDataUrl(cleanBase64(contentMod.default)),
  };
  return cachedAssets;
}
