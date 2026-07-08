#!/bin/zsh
# 双击本文件即可启动「AI 客户背调工作台」网站
# 关闭这个终端窗口 = 关闭网站

cd "$(dirname "$0")"

PORT=4174
URL="http://127.0.0.1:$PORT"

# 如果已有旧实例占用端口，先关掉
OLD=$(lsof -ti :$PORT 2>/dev/null)
if [ -n "$OLD" ]; then
  echo "检测到已在运行的服务，先重启…"
  echo "$OLD" | xargs kill 2>/dev/null
  sleep 1
fi

echo "正在启动 AI 客户背调工作台…"
echo "网址：$URL"
echo "（不要关闭这个黑色窗口，关掉就等于关闭网站）"
echo ""

# 3 秒后自动用默认浏览器打开
( sleep 3; open "$URL" ) &

# 启动服务（前台运行，日志显示在本窗口）
.venv/bin/python webapp/server.py
