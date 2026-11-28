@echo off
chcp 65001 >nul
setlocal
set "SRC=%~dp0.."
set "DST=%LOCALAPPDATA%\Microsoft\Windows\Fonts"
if not exist "%DST%" mkdir "%DST%" 2>nul
echo 正在安装 PPT 使用的两款字体（与 PPTX 内嵌字体完全一致）...
copy /Y "%SRC%\embed\SourceHanSerifCN-Heavy.ttf" "%DST%\" >nul 2>&1
copy /Y "%SRC%\embed\TencentSansW7.ttf" "%DST%\" >nul 2>&1
if errorlevel 1 (
  echo 复制到用户字体目录失败，可尝试右键字体文件 ^> 为所有用户安装。
) else (
  echo 已安装到：%DST%
)
echo.
echo 请重启 PowerPoint / WPS 后再打开 PPT。
echo 注意：腾讯体 W7 仅供个人学习 / 校内非商业答辩展示。
pause
