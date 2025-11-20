#!/bin/bash
# Chrome 远程调试启动脚本
#
# 使用方法:
# 1. 在终端运行: bash start_chrome_debug.sh
# 2. Chrome 会以调试模式启动
# 3. 然后登录 BMO 网页
# 4. 保持 Chrome 窗口打开，运行自动化脚本

# 关闭所有 Chrome 进程（重要：保存所有工作后再运行）
echo "正在关闭现有的 Chrome 进程..."
killall "Google Chrome" 2>/dev/null

# 等待进程完全关闭
sleep 2

# 以远程调试模式启动 Chrome
echo "启动 Chrome (调试模式，端口 9222)..."
"/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" \
  --remote-debugging-port=9222 \
  --user-data-dir="/tmp/chrome_debug_profile" &

echo ""
echo "✓ Chrome 已启动在调试模式"
echo ""
echo "下一步操作:"
echo "1. 在打开的 Chrome 窗口中登录 BMO 网页"
echo "2. 保持 Chrome 窗口打开"
echo "3. 在另一个终端运行: python3 bmo_payroll_auto.py"
echo ""
