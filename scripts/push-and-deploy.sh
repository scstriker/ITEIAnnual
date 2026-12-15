#!/usr/bin/env bash
# 本地一键建仓 / 绑定远程并 git push 触发 GitHub Actions 自动部署至 https://annual.sensor-cloud.org
set -euo pipefail

REPO_SLUG="${1:-scstriker/ITEIAnnual}"

echo "=== [1/3] 校验本地 Git 分支与工作区状态 ==="
git status --short

if ! git remote get-url origin >/dev/null 2>&1; then
  if command -v gh >/dev/null 2>&1 && gh auth status >/dev/null 2>&1; then
    echo "=== [2/3] 检测到已登录的 GitHub CLI (gh)，自动创建/关联私有仓库 ${REPO_SLUG} ==="
    gh repo view "${REPO_SLUG}" >/dev/null 2>&1 || gh repo create "${REPO_SLUG}" --private
    git remote add origin "https://github.com/${REPO_SLUG}.git"
  else
    echo "=== [2/3] 绑定远程地址 https://github.com/${REPO_SLUG}.git ==="
    git remote add origin "https://github.com/${REPO_SLUG}.git"
  fi
fi

if [ -n "${CLOUDFLARE_API_TOKEN:-}" ] && command -v gh >/dev/null 2>&1 && gh auth status >/dev/null 2>&1; then
  echo "检测到环境变量 CLOUDFLARE_API_TOKEN，自动同步至 GitHub Actions Secret..."
  printf '%s' "${CLOUDFLARE_API_TOKEN}" | gh secret set CLOUDFLARE_API_TOKEN -R "${REPO_SLUG}"
fi

echo "=== [3/3] 推送 main 分支触发 GitHub Actions -> https://annual.sensor-cloud.org 自动部署 ==="
git push -u origin main
echo "推送完成。GitHub Actions 将自动运行测试、构建并绑定部署 https://annual.sensor-cloud.org"
