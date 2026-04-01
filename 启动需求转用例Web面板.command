#!/bin/zsh
set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PROJECT_DIR="$SCRIPT_DIR"
cd "$PROJECT_DIR"

PORT=8788

echo "========================================"
echo "需求转测试用例 Web 面板启动器"
echo "项目目录: $PROJECT_DIR"
echo "========================================"

# 优先使用项目虚拟环境
if [[ -x "$PROJECT_DIR/.venv/bin/python3" ]]; then
  PYTHON_BIN="$PROJECT_DIR/.venv/bin/python3"
else
  PYTHON_BIN="python3"
fi

# 仅针对本启动器清理代理，避免通义调用被本地代理拦截（Tunnel 403）
for proxy_var in HTTP_PROXY HTTPS_PROXY ALL_PROXY http_proxy https_proxy all_proxy SOCKS_PROXY SOCKS5_PROXY socks_proxy socks5_proxy; do
  unset "$proxy_var"
done
export NO_PROXY="127.0.0.1,localhost,::1,dashscope.aliyuncs.com,.aliyuncs.com"
export no_proxy="$NO_PROXY"

# 端口占用检查
if lsof -nP -iTCP:${PORT} -sTCP:LISTEN >/dev/null 2>&1; then
  echo "检测到端口 ${PORT} 已被占用。"
  echo "可能已经有 Web 面板在运行，直接访问："
  echo "http://127.0.0.1:${PORT}"
  echo ""
  echo "按回车退出..."
  read
  exit 0
fi

echo "使用 Python: $PYTHON_BIN"
echo "代理设置: 已清理 HTTP(S)/SOCKS 代理，仅保留 NO_PROXY"
echo "正在启动服务..."
echo "启动后访问: http://127.0.0.1:${PORT}"
echo ""

# 后台启动服务，便于继续执行“自动打开浏览器”
"$PYTHON_BIN" "$PROJECT_DIR/scripts/testcase_web_app.py" &
SERVER_PID=$!

# 等待端口就绪（最多 10 秒）
READY=0
for i in {1..50}; do
  if lsof -nP -iTCP:${PORT} -sTCP:LISTEN >/dev/null 2>&1; then
    READY=1
    break
  fi
  sleep 0.2
done

if [[ "$READY" -eq 1 ]]; then
  echo "服务已就绪，正在尝试自动打开浏览器..."
  if open "http://127.0.0.1:${PORT}" >/dev/null 2>&1; then
    echo "已自动打开: http://127.0.0.1:${PORT}"
  else
    echo "自动打开浏览器失败，请手动访问: http://127.0.0.1:${PORT}"
  fi
else
  echo "服务启动超时，请检查终端日志。"
fi

echo ""
echo "按 Ctrl+C 停止服务。"
wait "$SERVER_PID"

echo ""
echo "服务已停止。按回车退出..."
read
