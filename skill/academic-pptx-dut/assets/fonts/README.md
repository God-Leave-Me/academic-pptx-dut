# 内置字体（v3.3）· 强制嵌入

用户指定：**正文 = 思源宋体 CN Heavy**，**标题 = 腾讯体 W7**；要求「强制嵌入，
没安装字体的电脑也能看」。

## 两层文件

| 位置 | 文件 | 用途 |
|---|---|---|
| 根目录 | `SourceHanSerifCN-Heavy.otf` | 思源宋体官方原版（OTF/CFF），备份 |
| `embed/` | `SourceHanSerifCN-Heavy.ttf` | **供嵌入**：官方 OTF 经 CFF→glyf 轮廓转换，字名/字形不变 |
| `embed/` | `TencentSansW7.ttf` | **供嵌入**：官方 TTF 原样 |

生成器 `premium_deck.py` 保存 PPTX 后**自动**调用 `embed_fonts.embed_inplace()`：
主 PPTX 自身就带字体，不再分「普通版 / 字体已嵌入版」两个文件。

## 之前「嵌了等于没嵌」的三个根因（v3.3 全部修掉）

1. **`ppt/fonts/*.fntdata` 必须是 EOT 容器**，不是原始 TTF 字节。
   PowerPoint / WPS / LibreOffice 25.8+ 都按 EOT 解析，原始 TTF 会被**静默忽略**。
   `eot.py` 逐字节对齐 LibreOffice 25.8 `EOTConverter.cxx`（Version `0x00020002`、
   Flags 0、80 字节头 + 4 个名字串 + 固定尾部 + 原始字体数据），并与 Apache POI
   真实 `font.fntdata` 样本对照过。
2. **`presentation.xml` 根必须有 `embedTrueTypeFonts="1"`**，否则读取方根本不读
   `p:embeddedFontLst`。同时设 `saveSubsetFonts="0"`（嵌全字库，收件人可继续编辑）。
3. **PowerPoint 只嵌 .ttf（glyf 轮廓）**（微软 KB 908475）。思源宋体官方版是
   OTF/CFF，会被跳过。`otf2ttf.py` 用 fontTools + cu2qu 把轮廓转成 glyf、
   补齐 `loca` 表，字名保持 `Source Han Serif CN Heavy` / `思源宋体 CN Heavy`。

另外主题 `fontScheme` 的 major/minor 也换成这两款，避免占位符回退到 Arial/Calibri；
`p:font typeface`、字体 name 表 family、EOT 头 FamilyName 三者严格一致。

## 自检（能证明包里真有可用字体文件）

```bash
python scripts/embed_fonts.py --input out/slides.pptx --check
```

会打印：2 个 EOT 部件、`embedTrueTypeFonts=1`、解包出的 TTF 大小与轮廓类型、
family 与 typeface 是否匹配、全稿无微软雅黑/Arial 残留 → `PASS`。
`eot.extract_font()` 能从 fntdata 完整解出原始 TTF，用 fontTools/PIL 可直接打开。

实证对照（本沙盒）：完全无这两款字体的 fontconfig 环境渲染主 PPTX，PDF 字体是
Linux Libertine / MiSans 等替代字体；把**仅从 PPTX 解出的两个 TTF** 放进该环境，
`pdffonts` 立刻变成 `TencentSansW7` + `SourceHanSerifCN-Heavy` 且 `emb=yes`。

## 使用

```bash
python scripts/install_fonts.py                        # 装到用户字体目录（与嵌入版同一文件）
python scripts/install_fonts.py --xdg /data/workspace/.local   # Linux / 沙盒渲染用
python scripts/embed_fonts.py --input in.pptx --output out.pptx
python scripts/embed_fonts.py --input out.pptx --force          # 原地强制嵌入
python scripts/embed_fonts.py --input out.pptx --check
```

## 软件兼容与兜底（重要）

- **PowerPoint / WPS / LibreOffice 25.8+** 会自动读取 PPTX 内嵌字体，收件人无需安装。
- **LibreOffice ≤ 25.2（含本沙盒的 7.3）不支持导入 PPTX 嵌入字体**，本地预览仍可能
  掉字。这是读取方版本限制，不是文件没嵌。交付包里附 `安装字体-*.bat/.sh` 作兜底。
- **PDF 版本来就嵌入字体**，任何设备都能正确显示，可作放映备份。

## 授权

- 思源宋体 CN Heavy：SIL OFL 1.1（`OFL-SourceHanSerif.txt`）。`embed/` 下的 TTF 是
  轮廓格式转换版，字形未改、字名未改，仅随 PPTX 嵌入分发，不作为独立字体产品发布。
- 腾讯体 W7：版权归腾讯科技（深圳）有限公司，官方未对外授权，仅个人学习 /
  校内非商业答辩展示（见 `LICENSE-NOTICE-TencentSansW7.txt`）。商用或对外发布请先
  取得腾讯授权。
