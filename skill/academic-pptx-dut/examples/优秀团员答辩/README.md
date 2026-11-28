# 示例：优秀团员答辩（党团红 · 全量图片版 · 18 页）

作者：GodLeaveMe · 学术风pptx(DUT Version) v3.6

依据《31 数理2503 陈杭喆.pdf》重排。主题「优秀团员答辩」，
思想建设 / 志愿服务 / 组织活动前置，党团红 `party-red`，导航去除，
新增 2 项奖项只留空位。

**原稿 13 页共 53 张有效图片，本示例 53 张全部落位、0 遗漏**：
内容图按原稿页归属分到各主题页，版式素材集中到索引页；
`photo_grid` 按真实宽高比自适应，cover 裁剪量 0、无留白、不拉伸；
封面用 `photo_backdrop` 满版原稿照片。

文件：
- `content.json` — 18 页内容（含 `meta.source_images` 53 张清单）
- `build_demo.py` — 单一源，断言 53 张全覆盖后生成 content.json
- `script_content.py` — 18 页逐页讲稿
- `figs_all/` — 53 张原稿图片
- `image_manifest.json` — 原稿页码 / 宽高 / 比例清单
- `layout_manifest.json` — v3.6 位置关系清单（bbox / 邻近文字 / 页标题 / sha1）
- `原稿图文位置核对.png` — 带同页文字标注的逐张核对总览
- `原稿53张逐张核对.png` — 逐张核对总览

复现（S = 技能根目录）：
```bash
cd "$S/examples/优秀团员答辩"
python "$S/scripts/extract_source_layout.py" --pdf 原稿.pdf --out figs_all \
    --manifest layout_manifest.json --sheet 原稿图文位置核对.png
python "$S/scripts/extract_source_images.py" --pdf 原稿.pdf --out figs_all \
    --manifest image_manifest.json --sheet 原稿53张逐张核对.png
python build_demo.py
python "$S/scripts/premium_deck.py" --content content.json --output out/slides.pptx
python "$S/scripts/lint.py" --input out/slides.pptx --profile premium
python "$S/scripts/premium_audit.py" content.json out/slides.pptx "优秀团员答辩"
```
期望：lint 0 错 0 警；audit「清单 53 张 / 已引用 53 张 / 遗漏 0 张」+ 全部通过。

**v3.6 原稿保真**：53 张图每项带 `src_id / source_page / caption`，
`meta` 声明 `source_manifest / declared_assets / no_generated_images`；
体检输出「零新生成图 未知来源 0 / 比例失真 0 / 图文对应缺项 0」。
规范见 `references/source-fidelity.md`。
