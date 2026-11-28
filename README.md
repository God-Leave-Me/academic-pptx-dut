<div align="center">

# academic-pptx-dut

**蓝白学术风 PPT 技能包（DUT Version）— DeepSeek Harness 插件**

把论文、开题报告、申报书丢给 AI，拿回一份能直接上台的原生可编辑 PPTX。

</div>

本仓库是一个 **DeepSeek Harness（DSH）插件 bundle**：安装后会把内置技能
`academic-pptx-dut` 注册为 DSH 会话技能，用于开题、中期、毕业答辩、组会进展、
文献精读/汇报、学术报告，以及大创 / 挑战杯 / 互联网+ 等答辩。

## 目录结构

| 路径 | 说明 |
|---|---|
| `skill/academic-pptx-dut/` | 标准 `SKILL.md` 技能目录（参考细则、Python 脚本、素材与字体、示例） |
| `cordis.patch.yml` | DSH 插件 patch：挂载 `@deepseek-ai/dsh-skill-filesystem` 并把技能注册为独立提供商 |
| `package.json` | DSH bundle 清单（`dsh.bundle.patch`） |
| `locale/` `icon.svg` `docs/` | 插件显示元数据与详情页 |

## 安装

### 方式一：DSH 插件管理器（推荐）

在 DSH 的 **Plugins** 面板 → **Add plugin**，选择本仓库目录（或已安装的本地副本），
或在会话里用插件管理工具安装该 bundle 目录。

安装后新建会话，技能 `academic-pptx-dut` 会出现在技能目录里。

### 方式二：作为普通技能放入技能根目录

把 `skill/academic-pptx-dut` 目录放到以下任一位置：

- 用户级：`~/.dsh/skills/`
- 项目级：`.dsh/skills/` 或 `.agents/skills/`

> 技能名必须为 kebab-case（本包即为 `academic-pptx-dut`）。

## 依赖

Python 3.10+：

```bash
python -m pip install python-pptx python-docx lxml Pillow pymupdf numpy matplotlib
```

导出 PDF / 渲染预览需要 LibreOffice（`soffice` 在 PATH 中）。

## 使用

直接跟 AI 助手说，例如：

> 帮我做开题答辩 PPT，讲 15 分钟，开题报告在附件里，模板只要用校徽。

> 用这篇论文做一次组会文献汇报，12 页左右，重点讲方法和 Fig. 3。

技能会先询问场合、时长、署名与配色布局，给出逐页大纲 → 生成 → 自检 →
逐页渲染核对 → 交付 PPTX、PDF、Word 讲稿。

## 许可

作者 GodLeaveMe · [MIT License](skill/academic-pptx-dut/LICENSE)。
内置字体与大连理工大学官方校徽权利归各自权利人。
