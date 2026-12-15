#!/bin/zsh
# 禁止生成包含本机绝对路径的 .pyc 缓存文件
export PYTHONDONTWRITEBYTECODE=1

SCRIPT_DIR="${0:A:h}"
pause_if_tty() {
  if [[ -t 0 ]]; then
    read -k 1 "?按任意键关闭..."
  fi
}

cd "$SCRIPT_DIR" 2>/dev/null || {
  MSG="无法读取当前外接硬盘文件夹，请在 macOS【系统设置 → 隐私与安全性 → 文件和文件夹】中允许访问“可移除宗卷”。"
  echo "❌ $MSG"
  [[ ! -t 0 ]] && /usr/bin/osascript -e "display alert \"需要外接硬盘访问权限\" message \"$MSG\" as warning" >/dev/null 2>&1
  pause_if_tty
  exit 1
}

PORT="${ERP_PORT:-8790}"
URL="http://127.0.0.1:${PORT}"
HEALTH_URL="${URL}/api/health"

# 严格校验 /api/health 服务指纹，防止把占用同端口的其他软件误判为本系统已启动
HEALTH_JSON="$(/usr/bin/curl -s --max-time 1 "$HEALTH_URL" 2>/dev/null || true)"
if [[ "$HEALTH_JSON" == *'"wecom-simple-erp"'* ]]; then
  echo "✅ 进销存工作台已在运行，正在为你打开浏览器：$URL"
  /usr/bin/open "$URL"
  exit 0
elif /usr/bin/curl -s --max-time 1 "$URL" >/dev/null 2>&1; then
  MSG="端口 ${PORT} 已被你电脑上的其他程序占用，请设置环境变量 ERP_PORT=8791 后重试。"
  echo "❌ $MSG"
  [[ ! -t 0 ]] && /usr/bin/osascript -e "display alert \"端口被占用\" message \"$MSG\" as warning" >/dev/null 2>&1
  pause_if_tty
  exit 1
fi

CANDIDATES=(
  "$SCRIPT_DIR/.venv/bin/python3"
  /Library/Frameworks/Python.framework/Versions/*/bin/python3(N)
  "/opt/homebrew/bin/python3"
  "$HOME/miniconda3/bin/python3"
  "$HOME/anaconda3/bin/python3"
  "/usr/local/bin/python3"
  "$(whence -p python3 2>/dev/null)"
  "/usr/bin/python3"
)

SELECTED_PY=""
BASE_PY=""
for py in "${CANDIDATES[@]}"; do
  if [[ -n "$py" && -x "$py" ]]; then
    [[ -z "$BASE_PY" ]] && BASE_PY="$py"
    if "$py" -c "import flask, openpyxl, reportlab, cryptography" >/dev/null 2>&1; then
      SELECTED_PY="$py"
      break
    fi
  fi
done

# 若无现成依赖环境，创建项目内隔离的 .venv 虚拟环境安装，绝不污染用户系统 Python
if [[ -z "$SELECTED_PY" ]]; then
  if [[ -z "$BASE_PY" ]]; then
    echo "❌ 未检测到 Python3，请先从 https://www.python.org 安装 Python 3.10 或更高版本。"
    pause_if_tty
    exit 1
  fi
  echo "📦 首次运行：正在项目目录创建独立虚拟环境 (.venv) 并安装基础组件..."
  "$BASE_PY" -m venv "$SCRIPT_DIR/.venv" && \
  "$SCRIPT_DIR/.venv/bin/python3" -m pip install --upgrade pip && \
  "$SCRIPT_DIR/.venv/bin/python3" -m pip install -r requirements.txt
  if [[ -x "$SCRIPT_DIR/.venv/bin/python3" ]] && "$SCRIPT_DIR/.venv/bin/python3" -c "import flask, openpyxl, reportlab, cryptography" >/dev/null 2>&1; then
    SELECTED_PY="$SCRIPT_DIR/.venv/bin/python3"
  else
    echo "❌ 独立虚拟环境依赖安装失败，请检查网络连接后重试。"
    pause_if_tty
    exit 1
  fi
fi

echo "=================================================="
echo "  🚀 正在启动：零AI · 通用企微指令进销存工作台"
echo "  访问地址：$URL （即将自动弹出浏览器）"
echo "  关闭窗口或点击网页右上角【关闭后台】即可停止服务"
echo "=================================================="

"$SELECTED_PY" -B app.py || {
  echo "❌ 服务异常退出，请查看上方提示。"
  pause_if_tty
}
