# 生图提示词模板、透明羽化管线与 GitHub 排版参考

## 1. 安全调用原则
- **严禁**把任何 API Key 写进脚本、Markdown、PPT 备注或对话里。
- [gen_motifs_template.py](../scripts/gen_motifs_template.py) 默认从环境变量 `IMAGE_API_KEY` 或通过 `--config` 参数传入的本地文本文件动态读取密钥。

## 2. 5 组经验证的极简氛围提示词（`gpt-image-2.6-sunburst`）

### A. 苹果页浅底光晕 + 同心细弧（`1536×1024`）
```text
Ultra-minimal editorial presentation slide background on solid flat #F6F7F9 cool off-white canvas.
ONLY in the far outer corners and top-right margin, add extremely delicate soft pale titanium-silver-blue
ambient light wash (very subtle 8-12% tint) and ultra-thin crisp hairline architectural concentric drafting arcs
and tiny faint crosshair marks fading into #F6F7F9. Keep 75% of the canvas completely clean solid #F6F7F9 for text.
Flat Swiss graphic design aesthetic, airy luminosity like Apple Keynote background.
Strictly NO text, NO letters, NO numbers, NO watermarks, NO phones, NO 3D blobs, NO borders.
```

### B. 安卓页薄荷浅晕 + 阶梯圆角线框（`1536×1024`）
```text
Ultra-minimal editorial presentation slide background on solid flat #F6F7F9 cool off-white canvas.
ONLY in the far outer bottom-right and top-right edges, add a very subtle soft pale mint-emerald (#DFF4E7)
atmospheric radial glow and ultra-thin faint architectural stepped rounded-square wireframe grid lines
fading smoothly into pure #F6F7F9. Keep 75% of the canvas completely clean solid #F6F7F9 for crisp typography.
Strictly NO text, NO letters, NO numbers, NO icons, NO phones, NO heavy shadows.
```

### C. 鸿蒙下钴蓝淡晕 + 广角轨道弧（`1536×1024`）
```text
Ultra-minimal editorial presentation slide background on solid flat #F6F7F9 cool off-white canvas.
ONLY along the far right and upper-right edges, add a very subtle soft pale cobalt-sky-blue (#E0ECFF)
luminous wash and ultra-thin delicate wide elliptical latitude-longitude orbital drafting arcs fading
smoothly into pure #F6F7F9. Keep 75% of the canvas completely clean solid #F6F7F9 for text.
Strictly NO text, NO letters, NO numbers, NO objects, NO icons, NO heavy shadows.
```

### D. 暗底线框轨道地球 + 星芒（`1024×1024`，后续转 RGBA 透明）
```text
Ultra-minimal precision technical vector illustration isolated on pure solid #0B0F17 deep obsidian black background.
A single refined glowing-slate and sapphire-blue (#3B82F6 and #64748B) ultra-fine wireframe geodesic globe sphere
surrounded by two tilted thin elliptical orbital rings and three tiny crisp 4-point star sparkles.
Delicate museum-grade drafting lineweight, generous empty pure #0B0F17 margin on all four sides,
subtle cinematic softness with zero visual clutter. Strictly NO text, NO letters, NO numbers, NO labels.
```

### E. 暖石展馆棉纸 + 45° 圆规辅助线（`1536×1024`，专供对比擂台）
```text
Ultra-minimal editorial monograph background paper texture on solid warm stone off-white #F2EFE9.
Delicate fine-art rag paper micro-grain, plus extremely faint hairline warm-taupe (#D8D0C4) geometric
drafting compass circles, subtle 45-degree diagonal guide lines intersecting softly near the top-right corner
and fading invisibly into clean empty #F2EFE9 across the center and left.
Strictly NO text, NO letters, NO numbers, NO logos, NO objects, NO coffee cups, NO borders.
```

## 3. 后处理管线（见 [prep_editorial_motifs.py](../scripts/prep_editorial_motifs.py)）
- 4 张背景图用 `ImageOps.fit(..., (1920, 1080), LANCZOS)` 严格匹配 16:9，存高质量 JPG。
- 黑底线框球体减去 `#0B0F17` 背景后，以最大通道差值计算 Alpha 并做轻度反预乘提亮，分别输出 `globe_crisp.png`（85% 峰值透明，用于 P07 聚焦）和 `globe_ghost.png`（36% 峰值透明，用于 P01/P10/P11 氛围底）。
- 浅底/暗底 3D 雕塑图按到画布底色的欧氏距离做羽化 Alpha，叠加外缘 4–5% 渐隐，彻底杜绝矩形框边。

## 4. 排版与 PPT 设计 GitHub 参考仓库
- [nevertoday/350-layout-compositions](https://github.com/nevertoday/350-layout-compositions)（~942★）：350 种版式构图速查
- [sunchaokun/PPT-Design-Skill](https://github.com/sunchaokun/PPT-Design-Skill)（~552★）：可编辑 PPTX 排版方向与视觉节奏
- [liustack/pptwise](https://github.com/liustack/pptwise)：中文断行、全角标点与瑞士网格规范（`design-swiss.md`）
- [slidevjs/slidev](https://github.com/slidevjs/slidev)（~49.9k★） & [zcag/tahta](https://github.com/zcag/tahta)：设计令牌主题与对比度
- [hakimel/reveal.js](https://github.com/hakimel/reveal.js)（~72.8k★） & [touying-typ/touying](https://github.com/touying-typ/touying)（~2.5k★）：极简留白与字阶参考
- [gitbrent/PptxGenJS](https://github.com/gitbrent/PptxGenJS)（~6.5k★）：JS 端可编辑 `.pptx` 生成方案
