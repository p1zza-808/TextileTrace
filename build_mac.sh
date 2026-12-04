#!/bin/bash
# 在 Mac 上执行：bash build_mac.sh
set -e
cd "$(dirname "$0")"
python3 -m venv .venv-mac
source .venv-mac/bin/activate
pip install -U pip
pip install -r requirements.txt
pyinstaller TextileTrace.spec --noconfirm
xattr -cr "dist/服饰色彩自动填表.app"
echo "完成：dist/服饰色彩自动填表.app"
