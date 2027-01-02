#!/usr/bin/env bash
# ExcelKit 一键体检（macOS / Linux）
# 双击运行，输出环境与授权诊断报告

cd "$(dirname "${BASH_SOURCE[0]}")" || exit 1

echo ""
echo "================================================================"
echo "   ExcelKit 一键体检"
echo "   目录: $(pwd)"
echo "================================================================"

if [ -x ".venv/bin/python" ]; then
    PY=".venv/bin/python"
    echo "  使用包内虚拟环境 .venv"
else
    PY="python3"
    echo "  使用系统 python3"
fi

if ! command -v "$PY" >/dev/null 2>&1 && [ ! -x "$PY" ]; then
    echo ""
    echo "  [失败] 未找到 Python，请先安装 Python 3.8 及以上版本"
    read -r -p "按回车键退出..." _
    exit 1
fi

echo ""
"$PY" -u _check_env.py

echo ""
read -r -p "按回车键退出..." _
