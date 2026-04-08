#!/bin/bash
cd "$(dirname "$0")"
echo "============================================================"
echo "来！让我天奇大师给你拆拆单"
echo "文件务必放在 桌面/拆弹专家 文件夹下，别问，问就是我懒"
echo "============================================================"
echo ""

echo "检查依赖..."
python3 -c "import pandas" 2>/dev/null
if [ $? -ne 0 ]; then
    echo "安装缺失的依赖..."
    pip3 install -r requirements.txt
    if [ $? -ne 0 ]; then
        echo ""
        echo "依赖安装失败，请手动安装："
        echo "  pip3 install -r requirements.txt"
        exit 1
    fi
    echo ""
fi

echo "启动程序..."
echo ""
python3 main.py