#!/bin/bash
# 双击本文件即可启动 FLUX 配单网页（macOS）
cd "$(dirname "$0")" || exit 1

echo "=========================================="
echo "  FLUX 沉浸声配单系统 - 本地服务"
echo "=========================================="
echo ""

# 检查依赖是否已安装
if [ ! -d "node_modules" ]; then
  echo "首次运行，正在安装依赖，请稍候..."
  npm install --cache ./.npm-cache
  echo ""
fi

echo "正在启动服务..."
echo "启动后请在浏览器打开： http://127.0.0.1:5173/"
echo ""
echo "提示：使用完后关闭本窗口即可停止服务。"
echo "=========================================="
echo ""

npm run dev
