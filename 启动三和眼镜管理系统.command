#!/bin/zsh
set -e

PROJECT_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_URL="http://127.0.0.1:5173/"
LAN_IP="$(ipconfig getifaddr en0 2>/dev/null || ipconfig getifaddr en1 2>/dev/null || echo "本机局域网IP")"
LAN_URL="http://$LAN_IP:5173/"

cd "$PROJECT_DIR"

if [ -x "$PROJECT_DIR/.tools/node-official/bin/node" ]; then
  export PATH="$PROJECT_DIR/.tools/node-official/bin:$PATH"
fi

if [ -x "$PROJECT_DIR/.tools/npm/bin/npm" ]; then
  export PATH="$PROJECT_DIR/.tools/npm/bin:$PATH"
fi

if curl -fsS "$APP_URLapi/health" >/dev/null 2>&1; then
  echo "三和眼镜管理系统已经在运行，正在打开浏览器..."
  open "$APP_URL"
  exit 0
fi

if [ ! -f "$PROJECT_DIR/dist/index.html" ]; then
  echo "dist/index.html 不存在。首次使用或源码更新后，请先在项目目录执行："
  echo "  npm install"
  echo "  npm run build"
  echo ""
  echo "当前项目目录：$PROJECT_DIR"
  read -n 1 -s "?按任意键关闭..."
  exit 1
fi

echo "正在启动三和眼镜管理系统..."

export HOST="${HOST:-127.0.0.1}"
npm run serve:local &
SERVER_PID=$!

sleep 1
open "$APP_URL"

echo ""
echo "本机访问：$APP_URL"
if [ "${ALLOW_LAN:-0}" = "1" ]; then
  echo "局域网访问：$LAN_URL"
else
  echo "局域网访问：默认关闭。如需开启，使用 ALLOW_LAN=1 运行本脚本。"
fi
echo "数据库文件：$PROJECT_DIR/data/glasses-factory.sqlite"
echo "备份目录：$PROJECT_DIR/backups"
echo "关闭这个窗口会停止本地服务。"

wait $SERVER_PID
