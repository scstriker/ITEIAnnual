#!/usr/bin/env node
/**
 * 一键将 ITEIAnnual 构建产物、API 子路由与门户入口卡片集成至本地 scstriker/ITEINav 仓库
 * 用法：
 *   npm run build:iteinav
 *   node scripts/integrate-into-iteinav.mjs --target /path/to/ITEINav
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..');

export function integrateIntoIteinav(targetRepoDir, options = {}) {
  const distDir = options.distDir || path.join(repoRoot, 'dist-iteinav');
  if (!fs.existsSync(targetRepoDir)) {
    throw new Error(`目标 ITEINav 仓库目录不存在: ${targetRepoDir}`);
  }

  // 1. 识别 ITEINav 静态资源根目录 (public/ 或 web/dist/)
  const publicRoot = fs.existsSync(path.join(targetRepoDir, 'public'))
    ? path.join(targetRepoDir, 'public')
    : path.join(targetRepoDir, 'public');
  const targetAnnualStatic = path.join(publicRoot, 'annual');
  fs.mkdirSync(targetAnnualStatic, { recursive: true });

  if (fs.existsSync(distDir)) {
    fs.cpSync(distDir, targetAnnualStatic, { recursive: true, force: true });
  }

  // 2. 拷贝后端 /api/annual 子路由与契约模块
  const targetModuleDir = path.join(targetRepoDir, 'src', 'modules', 'annual');
  fs.mkdirSync(targetModuleDir, { recursive: true });

  const workerSrcDir = path.join(repoRoot, 'worker', 'src');
  if (fs.existsSync(workerSrcDir)) {
    fs.cpSync(workerSrcDir, path.join(targetModuleDir, 'worker'), { recursive: true, force: true });
  }
  fs.copyFileSync(
    path.join(repoRoot, 'src', 'core', 'contract.ts'),
    path.join(targetModuleDir, 'contract.ts')
  );
  fs.copyFileSync(
    path.join(repoRoot, 'iteinav-integration', 'iteinav-hono-mount.ts'),
    path.join(targetModuleDir, 'mount.ts')
  );

  // 3. 写入/合并门户卡片注册表
  const cardSpec = JSON.parse(
    fs.readFileSync(path.join(repoRoot, 'iteinav-integration', 'iteinav-portal-card.json'), 'utf8')
  );
  const registryPath = path.join(publicRoot, 'iteinav-apps.annual.json');
  fs.writeFileSync(registryPath, JSON.stringify(cardSpec, null, 2) + '\n', 'utf8');

  return {
    staticTarget: targetAnnualStatic,
    moduleTarget: targetModuleDir,
    registryPath,
  };
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const idx = process.argv.indexOf('--target');
  const target = idx >= 0 ? process.argv[idx + 1] : process.env.ITEINAV_PATH;
  if (!target) {
    console.error('用法: node scripts/integrate-into-iteinav.mjs --target /path/to/ITEINav');
    process.exit(1);
  }
  const result = integrateIntoIteinav(path.resolve(target));
  console.log('已成功集成至 ITEINav:', JSON.stringify(result, null, 2));
}
