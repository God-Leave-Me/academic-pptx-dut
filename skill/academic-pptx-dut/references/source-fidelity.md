# v3.6 原稿保真规范：全量落位 / 零新生成 / 尺寸正确 / 图文对应

> 作者：GodLeaveMe · 适用于**用户上传了原 PPTX 或原 PDF** 的所有重排任务

## 用户原话与适用边界

> 「如果用户上传原 pptx/pdf，确保内容图片全部落位，不得新生成图片，
> 图片尺寸必须正确，文图必须内容完全对应（可以通过原 PPT 文件中位置关系辅助判断，
> 以内容为准）。」

**只要用户给了原文件，本规范优先于默认蓝白档位的生图通道**：默认档位里
「让 ChatGPT 网页画概念插画」「`images/*.prompt.md` 占位框」等做法**全部禁用**。
成品里每一张内容图都必须是原文件里那一张的原始字节。

## 四条红线（缺一不可，体检逐条卡）

| # | 红线 | 落地做法 | 体检判据 |
|---|---|---|---|
| 1 | **内容图片全部落位** | `extract_source_layout.py` 全量导出 + `meta.source_images` 声明 | 清单 N / 引用 N / 遗漏 0 |
| 2 | **不得新生成图片** | 禁用生图通道；不得用示意图、AI 插画、重绘图表、占位框替代原图；原文件字节不改动 | 成品 PPTX 里所有图片 blob 的 sha1 必须命中源清单或 `meta.declared_assets`；出现生图提示词字段直接判错 |
| 3 | **图片尺寸必须正确** | 按原始宽高比显示，不拉伸、不压扁、不把主体裁没；`smart` / `photo_grid` 比例自适应 | 每个 picture 的「有效显示比例」与原图比例误差 ≤2%；裁切总量 >35% 报警；内容图显示边长 <0.30 in 报警 |
| 4 | **文图内容完全对应** | **以内容为准**，位置关系辅助；每个图必须写 `src_id` + `source_page` + `caption` | 每个带 `file` 的组件项都有三项；`source_page` 与清单一致；`photo_grid.source_pages` = 内含图的页码集合 |

### 归属优先级（写进 agent 的决策顺序）

```
内容语义（读原稿文字、标题、图里写了什么）
  > 位置关系（同页 bbox 邻近文字、同栏、图注、页标题）
    > 版式美观（这一页还缺不缺图、格子排不排得满）
```

位置关系**只是辅助证据**：不能因为某张图在「志愿服务」页旁边，就把一张
课程成绩截图硬塞进志愿服务页；也不能为了把格子铺满，把 A 页的证书配到
B 页的文字下。先读 `content_hint` 与原稿正文判断主题，再决定落到哪一页。
跨页复用同一张图是允许的，但必须写清它服务的是哪段内容。

## 一、提取：图片 + 位置关系一起拿

```bash
# 原稿是 PDF
$PY $S/scripts/extract_source_layout.py --pdf 原稿.pdf --out figs_all \
    --manifest layout_manifest.json --sheet layout_contact.png

# 原稿是 PPTX（读 shape bbox、同页文字、标题字号）
$PY $S/scripts/extract_source_layout.py --pptx 原稿.pptx --out figs_all \
    --manifest layout_manifest.json --sheet layout_contact.png
```

清单每条：

```json
{
  "id": "p12_x4457",
  "file": "figs_all/p12_x4457.jpg",
  "source_type": "pdf",
  "page": 12,
  "bbox": [194, 166, 293, 264],
  "w": 190, "h": 190, "ratio": 1.0,
  "sha1": "…", "bytes": 7231,
  "near_text": [{"text": "累计志愿服务 25场", "distance": 132.4}, …],
  "heading": "从幕后记录到一线服务",
  "content_hint": "从幕后记录到一线服务 ｜ 累计志愿服务 25场 ｜ …"
}
```

- PDF 用 `page.get_image_rects()` 拿 bbox、`get_text('blocks'/'dict')` 拿邻近文字与标题；
  PPTX 用 shape 的 `left/top/width/height` 与同页文字框（含 group 递归）。
- 按感知哈希去重，与 v3.5 同一口径（原稿 53 张不变）。
- **必须打开 `layout_contact.png` 逐张看**：确认没有把内容图当装饰丢掉，
  并把 `content_hint` 与正文对照，写下每张图的归属。

## 二、声明：把归属表交给体检

```json
"meta": {
  "source_manifest": "layout_manifest.json",
  "source_images": ["figs_all/p01_x0006.jpg", "…"],
  "declared_assets": [
    "@/dut/dut-emblem-vector.png",
    "@/dut/dut-emblem-vector-white.png",
    "@/dut/dut-lockup-blue.png"
  ],
  "image_fit": "smart",
  "no_generated_images": true
}
```

`declared_assets` 只放技能自带的机构标识（校徽 / 横版组合），**不是内容图白名单**：
往这里塞内容图等于绕过红线 2，体检会把它当普通来源图处理。

每个图片项（含 `photo_grid.items` / `figure` / `fig_row.items` / 封面 `image`）：

```json
{
  "file": "figs_all/p12_x4457.jpg",
  "src_id": "p12_x4457",
  "source_page": 12,
  "caption": "p12·02（原稿第 12 页 · 志愿服务现场）"
}
```

`photo_grid` 另加 `"source_pages": [12]`，必须等于内部所有 item 的 `source_page` 集合。
末行余宽较大时，补位卡不要只写「原稿配图 · 全部保留」这类占位语，用
`spare_note` 写入**原稿同页的标题与邻近文字**（从 `layout_manifest.json` 的
`heading / near_text / content_hint` 取），让这块版面本身成为图文对应的证据。

**caption 写法**：写「原稿第 N 页配图」+ 从 `content_hint` / 原稿正文里能确认的
客观描述；原稿没标注的地点、人物、奖项名称一律不写。禁止出现
「AI 生成」「示意图」「待补」「此处插入」等占位词。

## 三、尺寸：三种模式，只有一个标准

| 模式 | 行为 | 用在哪 |
|---|---|---|
| `smart`（默认） | 框/图比例差 ≤2 倍 → `cover` 铺满；超宽横幅、超长截图 → `contain` 保完整 | 单图组件 |
| `cover` | 原生 crop 填满、不拉伸 | `photo_grid`、满版封面底图 |
| `contain` | 等比留白居中 | 校徽、锁标、二维码等不可裁标识 |

`photo_grid` 用「格子宽 = 行高 × 原图真实比例」做 justified rows，
**cover 裁剪量 0**：横图占宽格、竖图占窄格、超宽横幅独自成行。
`min_cell_w`（默认 0.30 in）会诊断「超长竖图被压成细条」：出现时**给该
图片墙更高的块高**，或把 `ratio<0.45` 的竖图单独成组（示例稿第 13 页把
3 张证书竖图的块高从 1.30 提到 2.25 in，格子宽回到 0.56 in 以上）。
smart 在 cover 需要裁掉 >35% 时自动改 contain，避免裁没主体。

体检按「可见区域比例 vs 框比例」算，不受 crop 迷惑：

```
可见区域比例 = (原图 w/h) × (1-crop_left-crop_right) / (1-crop_top-crop_bottom)
框比例       = shape_w / shape_h
两者相等（误差 ≤2%）→ 可见区域没有被拉伸变形
```

`cover` 裁掉两侧后，可见区域比例恰好等于框比例；`contain` 把 shape 本身
缩成原图比例、crop 全 0。两种情况都通过，只有「硬拉成别的比例」会被抓出来。

## 四、文图对应的复核动作（不能省）

1. 打开 `layout_contact.png`，逐张确认「这张图原稿在哪页、旁边写的什么」；
2. 读原稿正文，按**内容语义**把图分到主题页，写进 `GROUPS` / `items`；
3. `build_demo.py`（或等价构建脚本）断言：清单 N 张 = 分配 N 张，且每张
   `src_id / source_page / caption` 齐全；
4. 生成后跑体检，四条红线全部打印为 0；
5. 看渲染图：图有没有被裁头、有没有配错页、图注与图是否对得上。

## 五、验收

```bash
$PY $S/scripts/premium_audit.py content.json out/slides.pptx "稿名"
```

期望输出：

```
原稿图片：清单 53 张 / 已引用 53 张 / 遗漏 0 张
零新生成图：来源图 53 / 白名单资产 3 / 未知来源 0
尺寸正确：比例失真 0 / 过度裁切 0 / 过小内容图 0
图文对应：带图项 52 / 缺 src_id 0 / 缺 source_page 0 / 缺 caption 0 / 页码不符 0
全部通过
```

## 六、反例（都判不合规）

- 只挑「好看的」10 张，其余 43 张截图 / 证书 / 横幅丢掉 → 红线 1。
- 用文生图补一张「志愿服务示意图」让页面更满 → 红线 2。
- 把竖版证书强行拉成横格、把长截图裁成一条 → 红线 3。
- 把第 6 页的证书截图配到第 12 页「志愿服务」文字下，只因为那页有空位 → 红线 4。
- 图注写「营口研学现场」但原稿并未标注地点 → 内容红线（v3.4 已列为反面案例）。
