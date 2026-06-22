#!/usr/bin/env bash
# setup.sh — 检查并安装规范文档 skill 的依赖（python-docx）
#
# 用法: bash setup.sh

set -e

echo "=========================================="
echo "  规范文档 Skill - 环境检查"
echo "=========================================="

# 1. Python3
if command -v python3 >/dev/null 2>&1; then
    PY=$(command -v python3)
    PY_VER=$($PY --version 2>&1)
    echo "[OK] Python3: $PY_VER ($PY)"
else
    echo "[ERROR] 未找到 python3，请先安装 Python 3.8+。" >&2
    exit 1
fi

# 2. python-docx
if $PY -c "import docx" >/dev/null 2>&1; then
    DOCX_VER=$($PY -c "import docx; print(docx.__version__)" 2>&1)
    echo "[OK] python-docx 已安装: $DOCX_VER"
else
    echo "[..] python-docx 未安装，正在安装..."
    if $PY -m pip install --user python-docx >/dev/null 2>&1; then
        echo "[OK] python-docx 安装成功"
    else
        echo "[ERROR] python-docx 安装失败，请手动运行: pip install python-docx" >&2
        exit 1
    fi
fi

# 3. 验证核心模块可导入
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
if $PY -c "import sys; sys.path.insert(0, '$SCRIPT_DIR'); import doc_style; print('[OK] doc_style 模块可导入')" 2>&1; then
    :
else
    echo "[ERROR] doc_style.py 导入失败" >&2
    exit 1
fi

echo ""
echo "=========================================="
echo "  环境就绪 ✓"
echo "=========================================="
echo ""
echo "可用脚本："
echo "  python3 $SCRIPT_DIR/create_doc.py     # 从 JSON 大纲创建"
echo "  python3 $SCRIPT_DIR/format_content.py # 从 Markdown 格式化"
echo "  python3 $SCRIPT_DIR/check_doc.py      # 检查/校正文档"
