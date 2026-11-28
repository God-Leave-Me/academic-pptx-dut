# 学术风 PPTX（DUT Version）

蓝白学术风 PPT 技能包：把论文、开题报告、申报书丢给 AI，拿回一份能直接上台的 PPT。

## 这是什么

一个标准的 `SKILL.md` 技能目录，打包为 DeepSeek Harness 插件。安装本 bundle 后，
技能 `academic-pptx-dut` 会作为一个独立的 DSH 技能出现在会话技能目录里。

适用场景：

- 开题 / 中期 / 毕业答辩、组会进展、文献精读与文献汇报、学术报告。
- 大创 / 挑战杯 / 互联网+ 等答辩（配合 `dachuang-ppt` 或自带模板）。
- 竞选、活动策划与复盘。

## 主要能力

- **一页只讲一件事**：页顶一句判断，中间图、表、分点，页底一句结论。
- **17 种推荐页型、22 种版式**，按内容自动搭配。
- **蓝白信息图式、原生可编辑的 16:9 PPTX**（文字框 / 表格 / 形状，不是截图）。
- **高密度学术档位（默认大工蓝、党团红等 8 套配色、3 种布局）**：
  官方校徽植入、正文思源宋体 CN Heavy + 标题腾讯体 W7，生成时强制真嵌入，
  没装字体的电脑直接能看。
- **v3.6 原稿保真档位**：用户上传原 PPTX / PDF 时，全量落位 / 零新生成图 /
  尺寸正确 / 图文内容对应（位置关系辅助、以内容为准）。

## 使用流程

技能会先问场合、时长、署名与配色布局，给出逐页大纲 → 写 `content.json` →
生成 → `lint` / `premium_audit` 自检 → 逐页渲染核对 → 交付 PPTX、PDF、Word 讲稿。

## 依赖

Python 3.10+，需安装：

```bash
python -m pip install python-pptx python-docx lxml Pillow pymupdf numpy matplotlib
```

导出 PDF / 渲染预览需要 LibreOffice（`soffice` 在 PATH 中）。

## 安装到本机（除插件管理器外）

把 `skill/academic-pptx-dut` 目录放到底下任一技能根目录：

- 用户级：`~/.dsh/skills/`（DSH 用户技能根）
- 项目级：`.dsh/skills/` 或 `.agents/skills/`

技能名必须是 kebab-case（本包已是 `academic-pptx-dut`）。

## 作者与许可

作者 GodLeaveMe · MIT License。字体与官方校徽权利归各自权利人。
