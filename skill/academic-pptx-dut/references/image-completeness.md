# v3.5 原稿图片全量落位与尺寸适配规范

> 作者：GodLeaveMe

## 为什么写这一节

用户原话：「重排稿没有落实我的所有图片，少了很多图片，图文不并茂，插入的图片尺寸也
都不适配，还不如我原版的呢。」

根因有三条，逐条对应下面的硬规则：

| 症状 | 根因 | 硬规则 |
|---|---|---|
| 少了很多图片 | 只挑「精选图」，其余截图 / 证书 / 横幅被丢掉 | 原稿图片**一张不留**，全量落位 |
| 图文不并茂 | 每页 1–2 张图，纯文字块占满 | 内容页尽量每页配图；图多时用 `photo_grid` |
| 尺寸不适配 | `contain` 等比留白，竖图缩成邮票、横图上下两条白边 | 默认 `smart` + `photo_grid` 比例自适应 |

## 一、提取：一张都不能少

```bash
$PY $S/scripts/extract_source_images.py --pdf 原稿.pdf --out figs_all \
    --manifest image_manifest.json --sheet contact-sheet.png
```

- 按 `xref` 去重，过滤 `<100px` 的 2×2 透明占位像素；用 16×16 感知哈希去掉「同图多 xref」。
- 输出 `image_manifest.json`：每张含 `id / file / page(原稿页码) / w / h / ratio / colors`。
- **必须打开 contact-sheet 逐张看**，确认没有把内容图当装饰丢掉，也没有把装饰当内容硬编。
- 装饰性素材（背景渐变、横幅、色条、笔刷）**不删除**，集中到「原稿视觉素材索引」页落位；
  用户说「所有图片」，就包括这些。

## 二、声明：把清单交给体检

`content.json`：

```json
"meta": {
  "source_images": ["figs_all/p01_x0006.jpg", "figs_all/p01_x0009.jpg", "..."]
}
```

`premium_audit.py` 递归收集全文所有 `file / image / backdrop` 引用，与清单逐张比对，
打印「清单 N 张 / 已引用 M 张 / 遗漏 K 张」；**K>0 直接判不合规**。
不要靠人眼数图，靠体检卡住。

## 三、适配：三种模式

| 模式 | 行为 | 用在哪 |
|---|---|---|
| `smart`（默认） | 框/图比例差 ≤2 倍 → `cover` 铺满；超宽横幅、超长截图 → `contain` 保完整 | `figure` / `fig_row` / `split_dense` / `three_step` / `paper_card` |
| `cover` | 原生 crop 填满、不拉伸 | `photo_grid`、满版封面底图 |
| `contain` | 等比留白居中 | 校徽、锁标、二维码等不能裁的标识 |

单图组件都支持 `fit` 字段；**v3.5 收尾起 `build()` 会把 `meta.image_fit` 注入每个
未显式指定 `fit` 的块**，全局约定真正生效（本档位默认 `smart`，单块可覆盖）。
通用 demo 见 `examples/premium-demo.json`（6 张示例图清单核对 + `photo_grid`
比例自适应页）；原稿全量实例见 `examples/优秀团员答辩/`（53 张）。

## 四、`photo_grid`：比例自适应图片墙

```json
{
  "type": "photo_grid", "h": 3.6,
  "label": "原稿第 12 页 · 8 张志愿服务配图",
  "items": [
    {"file": "figs_all/p12_x4456.jpg", "caption": "原稿 p12 配图 ①"},
    {"file": "figs_all/p12_x4457.jpg", "caption": "原稿 p12 配图 ②"}
  ]
}
```

算法：读每张真实宽高比 → 贪心 justified rows → 二分行高贴合块高 →
**格子宽 = 行高 × 原图比例**，于是 `cover` 的裁剪量为 0：

- 横图（r≈1.8）占宽格，竖图（r≈0.32）占窄格，方图（r≈1）占方槽；
- 8.48 的超宽横幅独自成行，完整显示不被裁成一条；
- 末行不无限拉高，余宽补「原稿配图 · 全部保留」说明卡，不裸露白底；
- 每格底部独立图注条（不压画面），`caption_h` 可调。

## 五、图注与内容红线

- 每张图**必须有 caption**；未标注地点 / 人物 / 奖项的，写「原稿第 N 页配图」，
  不擅自指认。上一版曾用「营口」「西炮台」给未标注图配文，已作为反面案例。
- 数值、奖项、课程只来自用户材料；新增奖项留空位，不替本人补写名称。
- 图片按**原稿页归属**分组到主题页，不为了好看把证书塞进志愿服务页。
- 交付包里保留 `figs_all/` 与 `image_manifest.json`，用户能自己核对「一张没少」。

## 六、验收

```bash
$PY $S/scripts/premium_audit.py content.json out/slides.pptx "稿名"
# 期望：原稿图片：清单 53 张 / 已引用 53 张 / 遗漏 0 张
```

再看渲染图：图是否铺满格子、竖图有没有被裁头、超宽横幅是否完整、
每页是否都有图。三步都过才算「落实了所有图片」。

---

## 七、v3.6 升级

本节解决「原稿图片全量落位」；用户上传原 PPTX / PDF 时还有三条更硬的约束：
**不得新生成图片、尺寸必须正确、文图内容必须完全对应**。
见 [source-fidelity.md](source-fidelity.md)，并改用
`extract_source_layout.py`（图片 + 位置关系 + sha1）替代本节的
`extract_source_images.py`。四条红线由 `premium_audit.py` 统一体检。
