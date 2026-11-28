# 更新记录

> 作者：GodLeaveMe

## 3.6（2026-11-28）· 原稿保真：全量落位 / 零新生成 / 尺寸正确 / 图文对应

用户原话：「如果用户上传原 pptx/pdf，确保内容图片全部落位，不得新生成图片，
图片尺寸必须正确，文图必须内容完全对应（可以通过原 PPT 文件中位置关系辅助判断，
以内容为准）」。

- **新工具** `scripts/extract_source_layout.py`：PDF 取 `get_image_rects()` 与
  `get_text()`；PPTX 取 shape bbox 与同页文字框（含 group 递归）；输出
  `layout_manifest.json`（id/page/bbox/ratio/sha1/near_text/heading/content_hint）
  与 `layout_contact.png`。归属判断顺序：内容语义 > 位置关系 > 版式美观。
- **体检四条红线**：`premium_audit.py` 打印
  「清单 53 / 引用 53 / 遗漏 0」「来源图 53 / 白名单 3 / 未知 0」
  「比例失真 0 / 过度裁切 0 / 过小内容图 0」
  「带图项 53 / 缺 src_id 0 / 缺 source_page 0 / 缺 caption 0 / 页码不符 0」，
  任一非 0 判不合规；出现 `image_prompt` 等生图字段直接判错。
- **尺寸**：`smart` 在 cover 需裁 >35% 时改 `contain`；可见区域比例 = 框比例
  （误差 ≤2%）才算不拉伸；`photo_grid.min_cell_w=0.30` 诊断细条格子；
  示例稿第 13 页竖图块高 1.30→2.05 in，格子宽 ≥0.49 in。
- **图文对应**：每个图项强制 `src_id / source_page / caption`，
  `photo_grid.source_pages` 与内含图页码一致；余宽卡 `spare_note` 写原稿同页文字。
- `meta` 新增 `source_manifest / declared_assets / no_generated_images`；
  `build()` 注入 `meta.image_fit`。
- 示例：`examples/优秀团员答辩/` 补 `layout_manifest.json` 与
  `原稿图文位置核对.png`；`examples/premium-demo.json` 补 `premium-layout.json`。
- 新增规范 `references/source-fidelity.md`；SKILL / README / INSTALL / 索引同步。

## 3.5（2026-11-28）· 作者统一 / 原稿图片全量落位 / 尺寸适配

用户反馈：「作者统一为 GodLeaveMe」；「重排的 PPT 没有落实我的所有图片，少了很多图片，
图文不并茂，插入的图片尺寸也都不适配，还不如我原版的」。

- **作者**：作者署名统一为 `GodLeaveMe`，LICENSE / SKILL.md `author` / README /
  CHANGELOG / INSTALL / docs 同步；Adobe OFL 与腾讯体权利声明依法保留原权利人。
- **提取**：新增 `scripts/extract_source_images.py`，按 xref + 感知哈希导出原稿全部有效
  图片、manifest（原稿页码 / 宽高 / 比例）与逐张核对用 contact-sheet。
- **强制核对**：`meta.source_images` + `premium_audit.py` 递归比对所有 `file/image/backdrop`
  引用，遗漏即判不合规，并报告 PPT 图片对象数与无配图内容页。
- **尺寸适配**：`_pic` 默认 `smart`（接近比例 cover 铺满、超宽/超长 contain 保完整），
  各图片组件支持 `fit`；新增 `photo_grid` justified rows（格子宽 = 行高 × 原图比例，
  cover 裁剪量 0，末行余宽补说明卡）；新增 `photo_backdrop` 满版照片封面。
- **示例重排**：`examples/优秀团员答辩/` 改为 18 页，原稿 53 张有效图全部落位，
  按原稿页归属分组 + 视觉素材索引页收尾；图注只写「原稿第 N 页配图」不擅自指认。
- 新增规范 `references/image-completeness.md`。
- **收尾（本轮继续完成）**：`meta.image_fit` 由 `build()` 注入每个 block，真正生效；
  `agents/openai.yaml` 旧技能名 `$research-ppt-skill` 改为 `学术风pptx(DUT Version)`
  并补 `author: GodLeaveMe`；docs 仓库链接统一为 https://github.com/dnswang02/bluewhite-ppt-skills。
- **demo 同步**：`examples/premium-demo.json` 补 `author` / `meta.source_images` /
  `meta.image_fit`，新增 `photo_grid` 演示页；生成 13 页，audit 报
  「清单 6 张 / 已引用 6 张 / 遗漏 0 张」。
- 交付包重出：18 页主稿复跑全链（lint 0/0、audit 53/53/0、字体 PASS），
  skill 包与交付包重新打包为 v3.5。

## 3.4（2026-11-28）· 改名 / 导航去重 / 党团红 / 优秀团员答辩重排

用户要求：底部导航栏太拥挤、不好看且有重复（要么去除，要么优化）；新增红色配色供
党团主题；技能改名 `学术风pptx(DUT Version)`；用 skill 重排《31 数理2503 陈杭喆.pdf》，
主题改为优秀团员答辩，思想建设 / 志愿服务 / 组织活动前置，新增两项奖项留空位，用红色配色。

- **改名**：顶层目录与 SKILL.md `name` 改为 `学术风pptx(DUT Version)`；
  README / CHANGELOG / INSTALL / references 全部同步；脚本相对路径不受影响。
- **导航去重**：`_top_nav` 新增 `none`（完全去除）与 `slim`（默认，极简单行细线、
  无底色块）；页脚章节标签改由 `meta.footer_section` 控制，默认 `false`。
  旧 `tabs/pills/side` 保留兼容；`premium_audit.py` 打印导航样式便于验收。
- **第 8 套配色 `party-red` 党团红**：`#C8102E / #8A0B1E / #FDF8F5 / #F7E9E5 /
  #A50F26`，用于优秀团员答辩与党团主题；校徽按 VI 不改色。
- **重排示例** `examples/优秀团员答辩/`：14 页，章节顺序改为
  01 思想建设 → 02 志愿服务 → 03 组织活动 → 04 扎根突围；
  主题「优秀团员答辩」；新增 2 项奖项在荣誉页留「预留位」空卡，不替本人补写名称；
  配图从用户原 PDF 内嵌图片中提取，未标注地点不擅自指认。
- 自检：lint 0 错 0 警、`premium_audit` 全部通过（14 页 / 162.6 形状每页 /
  23 个图片对象）、`embed_fonts --check` PASS。

## 3.3（2026-11-28）· 字体强制真嵌入（主 PPTX 自带）

用户反馈：字体都没有嵌入文件，要求强制嵌入，让没安装字体的电脑也能看。

排查发现 v3.2 「写进包了但读取方不认」，三个独立根因叠加：

- `ppt/fonts/*.fntdata` 里写的是**原始 TTF 字节**，而 PowerPoint / WPS /
  LibreOffice 25.8+ 都按 **EOT 容器**解析，原始 TTF 被静默忽略。
- `ppt/presentation.xml` 根缺 **`embedTrueTypeFonts="1"`**，读取方不读
  `p:embeddedFontLst`；EOT 没有这个属性同样被忽略。
- 思源宋体 CN Heavy 官方版是 **OTF/CFF**，微软 KB 908475 明确 Office 只嵌
  `.ttf`（glyf 轮廓），OTF 会被跳过。

修复：
- 新增 `scripts/eot.py`：生成 EOT（Version `0x00020002`、Flags 0、80 字节头 +
  Family/Subfamily/Version/FullName 四个名字串 + 固定尾部 + 原始字体数据），
  逐字节对齐 LibreOffice 25.8 `vcl/source/font/EOTConverter.cxx`，并与 Apache POI
  `test-data/slideshow/font.fntdata` 真实样本核对字段布局；新增 `extract_font()`
  可从 fntdata 解出原始字体。
- 新增 `scripts/otf2ttf.py`：fontTools + cu2qu 把 CFF 轮廓转 glyf、**补齐 `loca` 表**
  （缺 loca 会产出无法打开的 TTF），字名与字形不变。生成
  `assets/fonts/embed/SourceHanSerifCN-Heavy.ttf`；腾讯体 W7 本就是 TTF，原样进 embed/。
- `embed_fonts.py` 重写：EOT 部件、`embedTrueTypeFonts="1"`、`saveSubsetFonts="0"`、
  主题字体方案同步、幂等清理旧部件/关系；`--check` 会解出真实 TTF 并核对轮廓类型、
  family 与 typeface 匹配、无朴素字体残留；`--force` 原地强制嵌入。
- **强制化**：`premium_deck.build()` 保存后立即 `embed_inplace()`，主 PPTX 自带字体，
  不再分「普通版 / 字体已嵌入版」。实测 `apply_notes.py`（python-pptx 重写包）后
  嵌入部件仍完整保留。
- 实证：完全无这两款字体的 fontconfig 环境渲染主 PPTX 得替代字体；把**仅从 PPTX
  解出的两个 TTF** 放进该环境，`pdffonts` 变为 `TencentSansW7` +
  `SourceHanSerifCN-Heavy`（emb=yes）。证明包里带的是完整可用字体文件。
- 兜底：交付包附字体安装文件与 Windows / macOS-Linux 一键安装脚本；PDF 字体必然嵌入。
- 限定：LibreOffice ≤ 25.2（含本沙盒 7.3）不支持导入 PPTX 嵌入字体，本地预览可能掉字；
  PowerPoint / WPS / LibreOffice 25.8+ 正常读取。
- 自检：lint 0 错 0 警、`premium_audit` 全部通过、`embed_fonts --check` PASS、
  python-pptx / LibreOffice / zip 完整性均通过。

## 3.2（2026-11-28）· 指定字体 / 去掉背景网格

用户要求：正文用「思源宋体 CN Heavy」，标题用「腾讯字体」，去安装并嵌入字体文件，
去掉 PPT 背景那些莫名其妙的网格。

- **字体换为两款官方原版**（`assets/fonts/`）：
  `SourceHanSerifCN-Heavy.otf`（思源宋体 CN Heavy，SIL OFL 1.1）作**正文**；
  `TencentSansW7.ttf`（腾讯体 W7）作**标题**。两款都不子集化、不改名：
  既符合思源宋体 OFL 保留字名规则，也保证 PPT 按 `typeface` 精确匹配嵌入字体。
  v3.1 的 6 个 DUT 定制子集与 `build_fonts.py` 已移除。
- **安装 + 嵌入**：`install_fonts.py` 改为安装目录内全部 otf/ttf；`embed_fonts.py` 的
  `FONT_MAP` 改为 2 个部件 / 2 个字体族，`--check` 阈值同步调整。
- **字体可配置**：content.json 顶层新增 `"fonts": {"display": ..., "body": ...}`，
  `premium_theme.configure_fonts()` 在 build 时应用；示例稿已显式写入。
- **去掉背景网格**：删除封面 / 目录的 `hairline_grid` 调用及 `premium_theme.hairline_grid`
  原语。图表文字改为动态读取 `T.FONTS['body'][0]`，不再硬编码旧字体名。
- **授权提示**：腾讯体 W7 为腾讯品牌字体，官方未对外授权；新增
  `assets/fonts/LICENSE-NOTICE-TencentSansW7.txt`，仅用于个人学习 / 校内非商业答辩展示，
  商业/对外用途需取得腾讯授权。思源宋体 OFL 许可证随包。
- 自检：lint `--profile premium` 0 错 0 警、`premium_audit` 全部通过、
  `embed_fonts --check` PASS（2 部件 / 2 字体族 / 无朴素字体残留）。
- 官方校徽、编辑式目录、全直角高密度、决策权规则全部保留。

## 3.1（2026-11-28）· 官方校徽 / 内置字体 / 编辑式目录

用户反馈：目录提纲 AI 味太重、PPT 没有植入校徽、字体缺乏设计、拒绝朴素方案、要求字体内置。

- **官方校徽植入**：从大连理工大学官网「学校 VI」页与站点 SVG 提取现行圆形校徽（蓝/反白）
  与校徽+标准字横版组合，存入 `assets/dut/`。每页右上放校徽，封面/目录左上放横版组合，
  深色页自动切反白。`meta.logo: "placeholder"` 才回退几何占位。附权利声明：著作权归学校，
  仅校内答辩非商业展示，不改色不变形，印刷以官方 CMYK / VI 手册为准。
- **内置专属字体**：`assets/fonts/` 随包带 4 族 6 个字体（DUT Serif Display / DUT Serif Text /
  DUT Sans Text / DUT Condensed），由 Source Han Serif/Sans SC + Barlow Condensed 按
  GB2312+符号集裁剪并重命名，避开 Source Han OFL 保留字名 `Source`；OFL 许可证随包。
  中文衬线标题 + 无衬线正文 + 窄体数字/英文带 1.5pt 字距，彻底替换微软雅黑/Arial。
- **字体真嵌入 PPTX**：`embed_fonts.py` 追加 `ppt/fonts/*.fntdata`、
  `p:embeddedFontLst`、`presentation.xml.rels` 与 fntdata 内容类型；
  `install_fonts.py` 装到用户字体目录；`build_fonts.py` 可重建子集。
  python-pptx / LibreOffice / zip 完整性 / 字体检查均通过。
- **目录与封面重做**：删掉深色 CONTENTS 竖栏与圆角编号方卡，改编辑式排版
  （官方横版标识、衬线大标题、幽灵数字、虚线引导、页码、竖排英文、技术线稿网格）；
  封面改衬线大标题 + 红竖线 + 幽灵 DUT + 线稿网格。新增 `hairline_grid` /
  `rotated_label` / `ghost_num` / `rich_line` / `highlight_parts` 原语。
- `premium_audit.py` 新增：全稿字体族检查（拒绝朴素字体）、校徽模式检查、图片对象数 ≥ 页数。
- 自检：lint `--profile premium` **0 错 0 警**、`premium_audit` 全部通过、
  `embed_fonts --check` PASS（6 部件 / 4 字体族 / 无朴素字体残留）。
- 决策权规则不变：出正式稿前仍须先问配色与布局。

## 3.0（2026-11-28）· 大工蓝默认 / 高密度直角 / 决策权

**用户反馈驱动**：v2.1「AI 味太重、留白太多、圆角太多、不充实」。本版回到原 skill 蓝白信息图的
信息密度，只借第二批样本（科研组会汇报 + Nature 综述导读）的排布骨架。

- **默认改为大连理工大学方案**：`dut-blue`（校徽标准色 C90 M45 Y0 K0，屏幕近似 `#0B4FA2`，
  印刷以官方 CMYK 为准）+ `dut_cover` 封面 + 页脚机构文字占位；校徽仍只画几何占位。
- **去除其他所有学校**：配色全部改为中性色名（dut-blue / bluewhite / navy / wine / purple /
  teal-gold / key-blue），代码、文档、示例、UI 不再出现任何机构名作为风格名；旧 key 仅静默别名。
- **7 套配色全部保留**，新增 `layout_profile` 三档：`dense`（默认，高密度经典）/ `mosaic`（回原
  info 版式）/ `cards`（章节直卡）。
- **决策权硬规则**：出正式稿前必须用 `ask_user_question` 问「配色 7 选 1」+「布局 3 选 1」；
  未答前只给默认效果预览，不替用户确认。写进 SKILL.md 一·C 与 excellent-samples.md 第二节。
- **直角与密度**：`premium_theme.rect` 强制 RECTANGLE（忽略 radius）；栅格留白压缩约 30%；
  内容区一页 2–3 块、块距 0.08 in；`premium_audit.py` 新增零圆角、页脚、形状数 ≥14/页检查
  （示例实测 ~136 形状/页）。
- **新增 7 个第二批素材组件**：`judgement_band` / `num_list`（圆形编号+虚线）/ `tag_rows` /
  `paper_card` / `split_dense` / `three_step` / `stat_inline` / `quote`，以及红色结论条与页脚。
  图注支持 `Fig. N | …（原文图）` 写法。
- **内容红线加固**：示例稿曾误把样本的「8760 小时 / 300+ 城市 / EnergyPlus」写进非洲企鹅稿，
  已全部替换为 `main.pdf` 真实口径；文档明写「样本内容只借句式与排布，不搬数据」。
- 修复：右上校徽与判断句章节标签叠字、页脚机构名与页码重叠、判断句/窄行文字溢出、chevron
  缺口遮编号（v2.1 已修）、中文 `lang=zh-CN` 断行（v2.1 已修）。
- 示例稿换成 12 页大工蓝高密度稿；lint `--profile premium` 与该稿 `premium_audit` 均 0 错 0 警。

## 2.1（2026-11-28）· 优秀答辩样本风格档位

**新增（学术风pptx(DUT Version)）**
- `references/excellent-samples.md`：从 5 份优秀答辩样本（酒红 / 亮蓝 / 紫 / 深蓝 / 藏青金配色）量化取色并逐页拆解，整理出 6 套主题、5 种封面、目录/章节/导航范式、12 类组件、字号阶梯、判断句标题与诚实标注规则，以及"不要做的事"。
- `scripts/premium_theme.py`：6 套主题 + 字号阶梯 + 原生绘制原语；所有中文 run 写入 `lang="zh-CN"`，避免 PowerPoint 按英文规则断行。
- `scripts/premium_deck.py`：样本风格生成器，支持 cover / toc / chapter / content / end 五类页，12 类组件（大数字卡、编号卡、双栏标题卡、箭头流程、深色表头表、带图注条图片、价值/局限矩阵、里程碑泳道、STAGE、参考文献卡、原生柱/折线图、说明条）。全部为原生形状、文字框、表格与图表。
- `scripts/premium_audit.py`：样本稿结构体检（主题一致、底部细条、深色块或大数字、大数字带口径、无空图位、无占位残留）。
- `lint.py --profile premium`：按样本档位放宽字号门槛（图注/导航/口径说明 10 pt 起），不改动默认档位行为。
- `examples/premium-demo.json`：13 页完整示例稿（Nature 藏青金）。
- SKILL.md 新增「一·B 优秀答辩样本风格档位」，明确与默认蓝白档位的分流、生成链与规则冲突顺序；`INSTALL.md` 补自检命令。

**修复**
- chevron 流程段左端 V 形缺口会遮住编号，文字起点退到缺口之后。
- 校徽占位由 3 字 9.5 pt 改为 2 字 12 pt，消除窄圆环折行与字号错误。
- 样本档位组件的小字号统一提升到可投影下限。

## 2.0（2026-11-10）

**通用**
- 去掉 Hermes 专属写法：`~/.venvs/ppt`、`~/.hermes/skills/...`、`~/Documents/Hermes成果`、`clarify` / `write_file` / `web_extract` / `MEDIA:` 等全部改成 `$PY` / `$S` / 通用描述；两份 SKILL.md 开头新增「运行约定」，说明提问、看图、生图通道、交付文件在不同 agent 下怎么做，以及配套技能缺失时的手工做法。
- frontmatter 规范成 `name / description / license / metadata`，description 写清触发场景与分流。
- 两个技能各补一份 `INSTALL.md`（原 README 引用但缺失）。
- **正文默认 18 pt**，已写进代码，不需要额外设置。

**学术风pptx(DUT Version)**
- SKILL.md 从 605 行 / 159 KB 压到 188 行 / 19 KB；原正文**无删减**迁入 9 份新 references（scenarios、intake-outline、visuals-rules、build-verify-deliver、page-writing、visual-rules、pitfalls、qa-checklist、templates-video-styles），主文件只留骨架、硬规则和“什么时候读哪份”的索引。
- `info_style.py` 新增 `FONT_TIERS`：默认 18 档（正文 18 / 小标题 20 / 说明 16 / 图注 14），`PPT_FONT_TIER=20|21|22|legacy` 换档。时间轴阶段框高度随字号自适应。
- `note(tone="red")` 与 `callout` 不再画红框浅红底（规则早已否掉，代码没跟上），改为浅蓝底细边框 + 红色关键词。
- 补上缺失的 `scripts/add_footer.py`、README 预览图 `docs/`；示例里引用了却从未发布的 4 张流程示意图（`p21–p24.jpg`）改成留空图位，不本机自绘。
- 配图规则改为：GPT 图没拿到就留空图位并在交付回复里列出，流程 / 结构 / 机理示意图本机一律不画。
- 两份示例按 18 档调整措辞与组件：生成日志与 lint 都是 0 错误 0 警告；去掉已停用的 `head_style: "bar"` 与红框强调。
- 修正文档矛盾：自定义模板文档里的“左端竖条”、代码注释推荐红框、踩坑表两行粘连。

**dachuang-ppt**
- `lib.py` 新增字号阶梯 `FS`（12 / 14 / 18 / 19 / 20 / 21 / 26 / 72）；`bullets()` 默认按规则出 ➤ 蓝箭头、1.40 行距、0.30 in 悬挂缩进，支持 `{"label", "text"}` 标签自动大一号。
- `deck-starter` 拷到任意目录都能跑（`DACHUANG_SKILL_DIR` 或常见技能目录自动找模板）；结束页按规则整块重绘，封面单位行删掉重画；页面按 18 pt 重排。
- 默认模板里残留的原项目人名、项目名、单位年份清成占位。
- 写死原项目文字、无法运行的 `build2.py` / `tpluse.py` / `shrink.py` 移到 `examples/project-reference/`，与通用脚本分开。

### 已知限制
- `学术风pptx(DUT Version)` 的两份示例早于 `spec_audit`，仍有图片尺寸下限、栏首写法等不合规项（原版即如此，本次未整体返工）。它们只当写法参考，新稿以 `page-types.json` 和 `spec_audit` 为准。
- 渲染以 LibreOffice 为准，字体回退时断行与 PowerPoint 略有差别。
