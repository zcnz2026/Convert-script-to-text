#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"
if [ ! -d "node_modules" ]; then
  echo "正在首次初始化工作台依赖..."
  npm install --no-audit --no-fund
fi
if [ ! -f "dist/index.html" ]; then
  npm run build
fi
echo "正在启动「剧本整理工作台」（关闭此终端窗口将停止后台本地桥接服务）..."
node server/main.mjs
