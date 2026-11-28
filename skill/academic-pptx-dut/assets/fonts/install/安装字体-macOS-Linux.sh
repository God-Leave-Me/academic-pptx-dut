#!/bin/sh
# 安装 PPT 使用的两款字体（与 PPTX 内嵌字体完全一致）
SRC="$(cd "$(dirname "$0")/.." && pwd)/embed"
case "$(uname -s)" in
  Darwin) DST="$HOME/Library/Fonts" ;;
  *)      DST="${XDG_DATA_HOME:-$HOME/.local/share}/fonts" ;;
esac
mkdir -p "$DST"
cp -f "$SRC/SourceHanSerifCN-Heavy.ttf" "$DST/"
cp -f "$SRC/TencentSansW7.ttf" "$DST/"
echo "已安装到：$DST"
if command -v fc-cache >/dev/null 2>&1; then fc-cache -f; fi
echo "请重启 PowerPoint / WPS / LibreOffice 后再打开 PPT。"
echo "注意：腾讯体 W7 仅供个人学习 / 校内非商业答辩展示。"
