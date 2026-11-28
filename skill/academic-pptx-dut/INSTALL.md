# 安装与依赖（任何 agent 通用）

本技能是一个**标准 SKILL.md 技能目录**：`SKILL.md`（给 agent 的操作手册）+ `references/`（按需读取的细则）+ `scripts/`（Python 脚本）+ `assets/`（示例与模板）。不绑定某个 agent。

## 1. 放到 agent 的技能目录

| 环境 | 放哪里 |
|---|---|
| Claude Code | `~/.claude/skills/<技能名>/`（个人），或项目里的 `.claude/skills/<技能名>/` |
| Claude 应用（claude.ai / 桌面端） | 把单个技能文件夹打成 zip，在设置的技能页上传 |
| Hermes Agent | `~/.hermes/skills/productivity/<技能名>/` |
| Codex 及其他支持 SKILL.md 的 agent | 放进它的技能目录（按所用版本的文档），或在会话里让它先读 `SKILL.md` |
| 不用 agent | 自己写 `content.json` / 页函数，直接调 `scripts/` 里的脚本 |

两个技能（`学术风pptx(DUT Version)`、`dachuang-ppt`）是**两个独立目录**，各自放一份；互相只在“选哪套”时提到对方，缺了另一套也能用。

## 2. Python 依赖（3.10+）

```bash
python -m pip install python-pptx python-docx lxml Pillow pymupdf numpy matplotlib
# 可选
python -m pip install jieba        # lint 断词检查更准
```

- 脚本用 `import pymupdf`，请装 PyMuPDF 1.24 以上（更早的版本只有 `import fitz`）。
- 想隔离环境：`python -m venv .venv && .venv/bin/pip install …`，之后把 `$PY` 设成这个解释器。SKILL.md 里的命令都写成 `$PY $S/scripts/…`：`$PY` = 这个 Python，`$S` = 技能目录。

## 3. 渲染与导出

- **LibreOffice**（`soffice` 在 PATH 里）：导出 PDF、渲染预览图。macOS 也会在 `/Applications/LibreOffice.app` 里自动找。
- **poppler**（`pdftoppm`）：`render.py` 把 PDF 转 PNG 时用；也可以改用 pymupdf 自己转。
- **Windows**：`render.py` 优先调 PowerPoint（需要 `pywin32`）；PowerPoint COM 报 `0x80004005` 时手动另存 PDF。
- **字体**：版式按「微软雅黑」排。Linux / macOS 没有时 LibreOffice 会回退到思源黑体 / 苹方等，断行略有差别；终稿以 PowerPoint 打开为准。

## 4. 字号

两套技能默认**正文 18 pt**（已写进代码，不需要额外设置）：

- `学术风pptx(DUT Version)`：`scripts/info_style.py` 的 `FONT_TIERS`。换档 `PPT_FONT_TIER=20`（或 21 / 22 / legacy），单项覆盖 `PPT_FONT_SIZES='{"para":18.5}'`。
- `dachuang-ppt`：`scripts/lib.py` 的 `FS` 字号阶梯（图注 12 / 标签 14 / 正文 18 / 分点小标题 19 / 首结论 20 / 尾结论 21 / 页眉 26 / 封面 72）。

## 5. 网页端 ChatGPT（可选）

大纲与概念插画默认交网页端 ChatGPT 做。agent 能操作浏览器（或装了 `chatgpt-web-planning` 之类的配套技能）就自动走；不能就把提示词写成 `images/*.prompt.md` 交给你，先用占位框排版，拿到图再替换。

## 6. 自检是否装好

```bash
# 学术风pptx(DUT Version)：在 assets/ 目录下生成 28 页示例
cd <技能目录>/学术风pptx(DUT Version)/assets
python ../scripts/dense_deck.py --content info-demo.json --output /tmp/demo.pptx
python ../scripts/lint.py --input /tmp/demo.pptx        # 期望：0 个错误、0 个警告

# dachuang-ppt：7 页骨架
cd <技能目录>/dachuang-ppt/deck-starter
python -m deck.build2                                    # 期望：saved out/样张.pptx  slides=7

# 高密度档位 v3.5（默认 dut-blue / 思源宋体 CN Heavy 正文 + 腾讯体 W7 标题 / 导航去重 / 党团红 / 字体强制嵌入）：见 references/excellent-samples.md
cd <任意目录>
S=<技能目录>/学术风pptx(DUT Version)
python $S/scripts/premium_deck.py --content $S/examples/premium-demo.json --output /tmp/premium.pptx
python $S/scripts/lint.py --input /tmp/premium.pptx --profile premium
python $S/scripts/premium_audit.py $S/examples/premium-demo.json /tmp/premium.pptx "自检稿"   # 期望：全部通过
# v3.1：内置字体真嵌入 + 本机安装（可选）
python $S/scripts/embed_fonts.py --input /tmp/premium.pptx --check          # 生成时已强制嵌入，期望 PASS
python $S/scripts/embed_fonts.py --input /tmp/premium.pptx --force              # 后处理后再强制嵌一次（幂等）
# /tmp/premium.pptx 即为自带字体的主文件，不再另出「字体已嵌入版」
python $S/scripts/install_fonts.py                                          # 装到用户字体目录
# Linux 渲染前：python $S/scripts/install_fonts.py --xdg <dir> 后按提示设 XDG_DATA_HOME 并 fc-cache -f
# 出正式稿前先问用户：配色（7 选 1）+ 布局（dense / mosaic / cards）
# 示例配图随包放在 assets/premium/，用 @/premium/xxx.png 引用，与当前目录无关
```

### v3.4 导航与配色

```json
"meta": {"nav_style": "none", "footer_section": false}
```
`nav_style` 可选 `none`（去除）/ `slim`（默认极简）/ `tabs` / `pills` / `side`；
`footer_section` 默认 `false`。党团主题把 `theme` 设为 `party-red`。
完整示例见 `examples/优秀团员答辩/content.json`。

### v3.5 原稿图片全量落位

```bash
$PY $S/scripts/extract_source_images.py --pdf 原稿.pdf --out figs_all \
    --manifest image_manifest.json --sheet contact-sheet.png
```
把 manifest 的 `file` 列表写进 `content.json` 的 `meta.source_images`；
图片用 `photo_grid`（比例自适应）或 `figure` 的 `fit: "smart"` 落位。
`premium_audit.py` 会逐张核对，漏一张不合规。规范见
`references/image-completeness.md`。作者：GodLeaveMe。

### v3.6 原稿保真（用户上传了原 PPTX / PDF 时必走）

```bash
# 原稿是 PDF
$PY $S/scripts/extract_source_layout.py --pdf 原稿.pdf --out figs_all \
    --manifest layout_manifest.json --sheet layout_contact.png
# 原稿是 PPTX（读 shape bbox、同页文字、标题字号）
$PY $S/scripts/extract_source_layout.py --pptx 原稿.pptx --out figs_all \
    --manifest layout_manifest.json --sheet layout_contact.png
```

`content.json` 顶层 `meta` 写：
```json
{
  "source_manifest": "layout_manifest.json",
  "source_images": ["figs_all/p01_x0006.jpg", "..."],
  "declared_assets": ["@/dut/dut-emblem-vector.png", "..."],
  "no_generated_images": true,
  "image_fit": "smart"
}
```
每个图项写 `src_id / source_page / caption`；`photo_grid` 再加 `source_pages`。
**禁用生图通道**：不画概念插画、不用示意图替代原图。
验收：`premium_audit.py` 四条红线必须全部为 0。规范见
`references/source-fidelity.md`。作者：GodLeaveMe。
