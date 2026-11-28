<div align="center">

# 蓝白学术风 PPT 技能包

**把论文、开题报告、申报书丢给 AI，拿回一份能直接上台的 PPT。**

两套技能，一套管学术汇报，一套管比赛与项目答辩。

</div>

---

## 学术风 PPTX（DUT Version）

开题、中期、毕业答辩、组会进展、文献汇报、学术报告。

![学术风pptx(DUT Version) 生成效果](docs/images/research-scenes-overview.jpg)

- **一页只讲一件事**：页顶一句判断，中间是图、表和分点，页底一句结论，评委扫一眼就知道这页想说什么。
- **页型丰富不重样**：进展总表、问题拆解、论文框架、结果大图解读、对比表、时间轴计划等 17 种推荐页型、22 种版式，按内容自动搭配。
- **图文比例拿捏好**：论文原图尽量完整放大，结果图配“怎么读 / 看到什么 / 说明什么”三段解读。
- **学术语体**：标题和结论用名词化表述，没有口号、排比和“AI 味”套话，讲稿同步按同一口径写。

## 比赛与项目答辩：`dachuang-ppt`

大创、挑战杯、互联网+、学科竞赛、校级 / 省级项目申报与结题答辩。

![dachuang-ppt 生成效果](docs/images/dachuang-overview.jpg)

- **套你的模板**：在你给的学校或赛事模板上改，封面、目录、结束页原样保留风格；没有模板就用自带的蓝白模板。
- **短时评审友好**：通常 20 页以内、10 分钟左右，页数按答辩时长定，申报书是唯一内容来源，不编数据。
- **版面规整**：蓝色判断句开头、深蓝结论条收尾，分点带 ➤ 箭头和悬挂缩进，表格、卡片、指标一目了然。

## 高密度学术汇报档位（v3.5 · 大工蓝默认 · 党团红 · 原稿图片全量落位）

`学术风pptx(DUT Version)` 另含一套**高密度学术汇报档位**：默认大连理工大学「大工蓝」，
全直角、少留白、信息密（顶部判断句横条 + 深蓝标题条 + 编号列表 + 大图 + 红色结论条 + 页脚）。
已植入**大连理工大学官方校徽**（每页右上 + 封面/目录横版组合）；**正文思源宋体 CN Heavy、标题腾讯体 W7** 两款字体内置，且**生成时强制真嵌入主 PPTX**（EOT 部件 + `embedTrueTypeFonts="1"`，没装字体的电脑直接能看）；目录改为编辑式排版（衬线大标题 + 幽灵数字 + 虚线引导 + 竖排英文），不再有 AI 味方卡；**背景网格已去掉**。
内置 **8 套配色（新增党团红 party-red）**与 **3 种布局结构**，**出稿前必须询问用户选哪套配色、哪种布局**，不替用户决定。
规范见 `学术风pptx(DUT Version)/references/excellent-samples.md`，生成走 `premium_deck.py`，
自检走 `lint.py --profile premium` 与 `premium_audit.py`。12 页示例见 `examples/premium-demo.json`。
配色不绑定任何学校；校徽权利声明见 `assets/dut/README.md`，腾讯体授权提示见 `assets/fonts/LICENSE-NOTICE-TencentSansW7.txt`。

## 两套共同的默认规则

- **正文 18 pt**，投影坐在后排也看得清；放不下就压缩条目或拆页，不缩小字号硬塞。
- **每一页都是 PowerPoint 原生元素**（文字框、表格、形状），不是截图，打开就能改。
- **红色只点关键词**，一页最多 4 处；不用红框色块，也不用“左侧竖条 + 大号数字”的卡片。
- **示意图不乱画**：流程图、机理图没有合适的素材时留出空图位，并写好生图提示词，交给网页端 ChatGPT 等工具生成后再填进去。
- **一次交齐**：PPTX、PDF、逐页对应的 Word 讲稿。

## 怎么用

**1. 放进 AI 助手的技能目录**（两套可以只装一套）

```bash
git clone https://github.com/dminghao12-dotcom/bluewhite-ppt-skills.git
cp -R "学术风pptx(DUT Version)" ~/.claude/skills/
cp -R bluewhite-ppt-skills/dachuang-ppt      ~/.claude/skills/
```

| 你用的是 | 放到哪里 |
|---|---|
| Claude Code | `~/.claude/skills/`（或项目里的 `.claude/skills/`） |
| Claude 网页 / 桌面应用 | 把单个技能文件夹压成 zip，在设置的技能页上传 |
| Hermes Agent | `~/.hermes/skills/productivity/` |
| Codex 等其他支持 `SKILL.md` 的助手 | 放进它的技能目录，或让它先读 `SKILL.md` |

**2. 装依赖**：Python 3.10+，另需 LibreOffice（导出 PDF 和预览用）

```bash
python -m pip install python-pptx python-docx lxml Pillow pymupdf numpy matplotlib
```

**3. 直接跟 AI 助手说**

> 帮我做开题答辩 PPT，讲 15 分钟，开题报告在附件里，学校模板只要用校徽。

> 用这篇论文做一次组会文献汇报，12 页左右，重点讲方法和 Fig. 3。

> 帮我做大创中期答辩，模板和申报书都在附件里，10 分钟。

它会先问清场合、时长、署名和材料，给出逐页大纲（每页写明页型和图位大小），再生成、自检、逐页看渲染图，最后交给你 PPTX、PDF 和 Word 讲稿。

<details>
<summary>不用 AI 助手，直接跑脚本</summary>

```bash
# 学术场景：用自带示例生成
cd 学术风pptx(DUT Version)/assets
python ../scripts/dense_deck.py --content scenes-demo.json --output demo.pptx
python ../scripts/lint.py --input demo.pptx

# 比赛答辩：7 页骨架（回到仓库根目录再进）
cd ../../dachuang-ppt/deck-starter
python -m deck.build2          # 输出 out/样张.pptx
```

写自己的稿子时，复制 `学术风pptx(DUT Version)/assets/page-types.json` 里的页型骨架，只替换文字和图片。

</details>

---

<div align="center">
<sub>示例页面均为技能包实际生成，内容与数据为演示用；示例中的校徽请换成你自己单位的。安装细节见各技能的 <code>INSTALL.md</code>，更新记录见 <a href="CHANGELOG.md">CHANGELOG.md</a>。MIT 许可。</sub>
</div>

---

## v3.6 更新（2026-11-28）· 原稿保真四条红线

用户要求：「如果用户上传原 pptx/pdf，确保内容图片全部落位，不得新生成图片，
图片尺寸必须正确，文图必须内容完全对应（可以通过原 PPT 文件中位置关系辅助判断，以内容为准）」。

- 新增 `extract_source_layout.py`：从原 PDF / 原 PPTX 提取图片 **+ bbox + 同页邻近文字
  + 页标题 + sha1**，输出 `layout_manifest.json` 与带文字标注的核对总览图。
- `premium_audit.py` 增加四条红线体检：全量落位 / **零新生成图**（blob sha1 反查）
  / **尺寸正确**（可见区域比例 = 框比例，误差 ≤2%）/ **图文对应**
  （`src_id` + `source_page` + `caption`，页码与清单一致）。
- 归属顺序写死：**内容语义 > 位置关系 > 版式美观**；禁用生图通道；
  `smart` 裁切 >35% 自动改 `contain`；`photo_grid.min_cell_w` 防止超长竖图被压成细条。
- 规范：`references/source-fidelity.md`；示例 `examples/优秀团员答辩/` 与
  `examples/premium-demo.json` 均补齐声明并复跑通过。

## v3.5 更新（2026-11-28）· 作者 / 图片

- 作者统一为 **GodLeaveMe**（LICENSE、SKILL.md、文档全同步；字体与校徽权利归原权利人）。
- 新增 `extract_source_images.py`：从原稿 PDF 全量提取图片 + manifest + 核对用总览图。
- 新增 `photo_grid` 自适应图片墙（按真实比例排布，cover 裁剪量 0）与 `smart` 图片适配；
  `premium_audit.py` 强制核对 `meta.source_images` 是否**一张不漏**。
- 新增 `variant: 'photo_backdrop'` 满版照片封面；示例 `examples/优秀团员答辩/` 重排为
  18 页，原稿 53 张有效图全部落位。
- 规范：`references/image-completeness.md`。
- **收尾同步**：`agents/openai.yaml` 的技能名与作者、docs 里的仓库链接全部对齐；
  `meta.image_fit` 由 `build()` 注入生效，不再是空声明。
- **demo 同步**：`examples/premium-demo.json` 升级到 v3.5 —— 顶层 `author`、
  `meta.source_images`（6 张示例图全量核对）、`meta.image_fit: smart`，
  并新增一页 `photo_grid` 比例自适应演示页（13 页）。
- 来源仓库：https://github.com/dnswang02/bluewhite-ppt-skills（用户本轮提供）；作者署名统一为 GodLeaveMe。

## v3.4 更新（2026-11-28）

- 技能改名为 **`学术风pptx(DUT Version)`**，目录与文档同步。
- 导航栏去重：默认 `slim` 极简单行，可 `none` 完全去除；页脚章节标签默认关闭。
- 新增 **党团红 `party-red`** 配色（第 8 套），供优秀团员答辩 / 党团主题使用。
- 新增完整示例 `examples/优秀团员答辩/`：14 页，思想建设 / 志愿服务 / 组织活动前置，
  新增 2 项奖项只留空位，配图取自原稿 PDF。
- 字体强制真嵌入链路（v3.3）保持不变，主 PPTX 自带 EOT 字体部件。
