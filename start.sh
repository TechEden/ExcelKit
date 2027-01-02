#!/bin/bash
# ExcelKit 一键启动脚本（统信 UOS / Linux 通用）
# 用法: ./start.sh

set -e

# ---- 颜色输出 ----
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
RED='\033[0;31m'
BLUE='\033[0;34m'
NC='\033[0m'

print_ok()   { echo -e "${GREEN}[✓]${NC} $1"; }
print_warn() { echo -e "${YELLOW}[!]${NC} $1"; }
print_err()  { echo -e "${RED}[✗]${NC} $1"; }
print_info() { echo -e "${BLUE}[i]${NC} $1"; }

# ---- 定位项目目录 ----
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

echo ""
echo "================================================"
echo "   ExcelKit 本地批处理工具  一键启动"
echo "================================================"
echo ""

# ---- 1. 检查 Python3 ----
print_info "步骤 1/4：检查 Python 环境"
if command -v python3 >/dev/null 2>&1; then
    PY_VER=$(python3 -c 'import sys; print("%d.%d" % sys.version_info[:2])')
    if python3 -c 'import sys; sys.exit(0 if sys.version_info >= (3, 8) else 1)'; then
        print_ok "Python $PY_VER 已安装"
    else
        print_err "Python 版本过低（当前 $PY_VER，需要 3.8+）"
        print_warn "请执行: sudo apt install python3"
        exit 1
    fi
else
    print_err "未检测到 python3"
    print_warn "请执行: sudo apt install python3 python3-pip python3-venv"
    exit 1
fi

# ---- 2. 创建/激活虚拟环境 ----
print_info "步骤 2/4：准备虚拟环境"
VENV_DIR="$SCRIPT_DIR/.venv"
if [ ! -d "$VENV_DIR" ]; then
    print_info "首次运行，创建虚拟环境..."
    python3 -m venv "$VENV_DIR" || {
        print_warn "venv 模块不可用，尝试安装 python3-venv"
        sudo apt install -y python3-venv
        python3 -m venv "$VENV_DIR"
    }
    print_ok "虚拟环境创建完成"
else
    print_ok "虚拟环境已存在"
fi
source "$VENV_DIR/bin/activate"

# ---- 3. 安装依赖 ----
print_info "步骤 3/4：检查依赖"
NEED_INSTALL=0
for pkg in flask openpyxl cryptography flask_cors; do
    python3 -c "import $pkg" 2>/dev/null || { NEED_INSTALL=1; break; }
done
if [ $NEED_INSTALL -eq 1 ]; then
    print_info "安装依赖中（首次较慢，请稍候）..."
    pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple -q || {
        print_err "依赖安装失败"
        print_warn "请手动执行: pip install -r requirements.txt"
        exit 1
    }
    print_ok "依赖安装完成"
else
    print_ok "依赖已就绪"
fi

# ---- 4. 启动应用 ----
print_info "步骤 4/4：启动服务"
PORT="${FLASK_PORT:-5001}"
HOST="127.0.0.1"
export FLASK_HOST="$HOST"
export FLASK_PORT="$PORT"

echo ""
echo "================================================"
echo -e "  ${GREEN}服务已启动${NC}"
echo "  访问地址:  http://$HOST:$PORT"
echo "  按 Ctrl+C 可停止服务"
echo "================================================"
echo ""

# 后台延时打开浏览器
(
    sleep 2
    URL="http://$HOST:$PORT"
    if command -v xdg-open >/dev/null 2>&1; then
        xdg-open "$URL" >/dev/null 2>&1 || true
    elif command -v gio >/dev/null 2>&1; then
        gio open "$URL" >/dev/null 2>&1 || true
    elif command -v firefox >/dev/null 2>&1; then
        firefox "$URL" >/dev/null 2>&1 || true
    fi
) &

# 启动 Flask
python3 app.py
