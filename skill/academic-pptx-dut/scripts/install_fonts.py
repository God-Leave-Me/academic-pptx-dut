# -*- coding: utf-8 -*-
"""把随包内置的两款官方字体安装到当前用户字体目录。

用法：
    python install_fonts.py                 # 装到当前系统用户字体目录
    python install_fonts.py --dest DIR     # 装到指定目录（沙盒/CI 用）
    python install_fonts.py --xdg DIR      # 装到 DIR/fonts 并打印 XDG_DATA_HOME 用法

默认安装 `assets/fonts/embed/` 下的两款 TTF（与 PPTX 内嵌的字体文件**完全相同**）：
  · SourceHanSerifCN-Heavy.ttf  思源宋体 CN Heavy（SIL OFL 1.1，正文；官方 OTF 经轮廓转 TTF）
  · TencentSansW7.ttf           腾讯体 W7（腾讯品牌字体，仅非商业展示，标题）
根目录的官方原版 OTF 仅作备份，不重复安装（避免同名两版冲突）。
"""
import argparse
import os
import platform
import shutil
import sys
from pathlib import Path

S = Path(__file__).resolve().parents[1]
FONTS = S / 'assets' / 'fonts'
EXT = ('.otf', '.ttf')


def user_font_dir():
    sysname = platform.system()
    if sysname == 'Windows':
        base = os.environ.get('LOCALAPPDATA') or str(Path.home() / 'AppData' / 'Local')
        return Path(base) / 'Microsoft' / 'Windows' / 'Fonts'
    if sysname == 'Darwin':
        return Path.home() / 'Library' / 'Fonts'
    return Path(os.environ.get('XDG_DATA_HOME') or Path.home() / '.local' / 'share') / 'fonts'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dest', help='指定目标字体目录')
    ap.add_argument('--xdg', help='装到该目录的 fonts/ 子目录，并打印渲染用环境变量')
    a = ap.parse_args()

    embed = FONTS / 'embed'
    src = embed if any(f.suffix.lower() in EXT for f in embed.iterdir()) else FONTS
    files = sorted(f for f in src.iterdir() if f.suffix.lower() in EXT)
    if not files:
        print('未找到内置字体，请检查 assets/fonts/', file=sys.stderr)
        sys.exit(1)

    if a.xdg:
        dest = Path(a.xdg).resolve() / 'fonts'
        extra = f'XDG_DATA_HOME={Path(a.xdg).resolve()}'
    else:
        dest = Path(a.dest).resolve() if a.dest else user_font_dir()
        extra = ''
    dest.mkdir(parents=True, exist_ok=True)
    for f in files:
        shutil.copyfile(f, dest / f.name)
    print(f'已安装 {len(files)} 个内置字体 -> {dest}')
    for f in files:
        print('  ·', f.name)
    if a.xdg:
        print('\n渲染/预览前先刷新字体缓存：')
        print(f'  {extra} fc-cache -f')
        print(f'  {extra} libreoffice --headless --convert-to pdf ...')
    elif platform.system() == 'Linux':
        print('\n刷新字体缓存：fc-cache -f')
    print('\nPowerPoint / WPS 需重启后才能在字体列表里看到新字体。')


if __name__ == '__main__':
    main()
