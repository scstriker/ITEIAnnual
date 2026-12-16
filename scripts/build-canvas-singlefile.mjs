#!/usr/bin/env node
/**
 * 构建 100% 离线自包含（零外部 CDN 请求、零服务端依赖）的单文件 HTML Web App (ITEIAnnual_WebApp.html)
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'vite';
import react from '@vitejs/plugin-react';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..');
const singleOutDir = path.join(repoRoot, 'dist-single');

async function main() {
  await build({
    root: repoRoot,
    base: './',
    configFile: false,
    plugins: [react()],
    define: {
      __ITEI_CANVAS_STANDALONE__: 'true',
    },
    build: {
      outDir: singleOutDir,
      emptyOutDir: true,
      sourcemap: false,
      target: 'es2022',
      cssCodeSplit: false,
      assetsInlineLimit: 10_000_000,
      rollupOptions: {
        output: {
          format: 'iife',
          name: 'ITEIAnnualApp',
          inlineDynamicImports: true,
        },
      },
    },
  });

  const assetsDir = path.join(singleOutDir, 'assets');
  const files = fs.readdirSync(assetsDir);
  const cssContent = files
    .filter((f) => f.endsWith('.css'))
    .map((f) => fs.readFileSync(path.join(assetsDir, f), 'utf8'))
    .join('\n');
  const jsContent = files
    .filter((f) => f.endsWith('.js'))
    .map((f) => fs.readFileSync(path.join(assetsDir, f), 'utf8'))
    .join('\n')
    .replace(/<\/script/gi, '<\\/script');

  const html = `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>年度总结工作台 · 机械工业仪器仪表综合技术经济研究所（ITEI）</title>
  <style>${cssContent}</style>
</head>
<body>
  <div id="root"></div>
  <script>${jsContent}</script>
</body>
</html>
`;

  const outFile =
    process.argv[2] ||
    '/working_dir/c_fd2eb522cf456708/artifacts/file_generation/ttl=63d/output/ITEIAnnual_WebApp.html';
  fs.mkdirSync(path.dirname(outFile), { recursive: true });
  fs.writeFileSync(outFile, html, 'utf8');
  fs.rmSync(singleOutDir, { recursive: true, force: true });
  console.log(`Built 100% offline self-contained Web App: ${outFile} (${(html.length / 1024).toFixed(1)} KB)`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
