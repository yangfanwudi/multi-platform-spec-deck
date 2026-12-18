---
name: multi-platform-spec-deck
description: >-
  Use this skill when summarizing and comparing multiple design systems (especially iOS HIG,
  Android Material 3, and HarmonyOS) into a plain-language, editorial-grade editable PPTX deck
  plus a companion Markdown cheat sheet and verified 1920x1080 slide PNGs. Encodes zero-shadow
  python-pptx precision drafting rules (effectRef idx=0), luminous aura + transparent alpha
  wireframe motifs, feature-matched visual discipline, and PowerPoint COM visual QA.
  Includes the verified "三端设计规范对比" benchmark deck (11 slides).
---

# 多端设计规范对比 PPT 工作流（标杆案例：三端对比）

把枯燥厚重的多套官方设计规范（如 iOS HIG / Android M3 / HarmonyOS）拆解成**「给人看的大白话 + 精密制图感 + 可无损编辑 PPTX + 配套速查 MD」**完整交付包。

> [!IMPORTANT]
> 本 Skill 的核心经验来自真实多轮迭代沉淀：既记录了怎么做出**高质感、零 AI 塑料感、零默认灰投影**的成稿，也明确标出了必须避开的翻车路线（错位 GitHub 截图、小字挤满屏、大号水印撞字、主题默认阴影）。

## 核心参考资料（按需阅读）

- 配色令牌、字阶底线、清阴影铁律与被淘汰风格清单：[01_排版视觉令牌与防AI坑指南.md](./references/01_排版视觉令牌与防AI坑指南.md)
- 11 页结构蓝图、大白话改写准则与防断词排版规则：[02_11页结构蓝图与大白话文案规范.md](./references/02_11页结构蓝图与大白话文案规范.md)
- 三端核验参数速查（2026-12-18）与 5 维对比根因：[03_三端规范速查与核验清单.md](./references/03_三端规范速查与核验清单.md)
- 极简氛围底纹生图提示词、透明羽化管线与 GitHub 排版参考：[04_生图提示词与GitHub排版参考.md](./references/04_生图提示词与GitHub排版参考.md)
- 标杆成稿与速查表：[examples/三端设计规范对比.pptx](./examples/三端设计规范对比.pptx) · [examples/三端设计规范对比速查.md](./examples/三端设计规范对比速查.md) · [previews/](./previews/)

## 可复用脚本

- [pptx_editorial_kit.py](./scripts/pptx_editorial_kit.py)：零阴影（`effectRef idx="0"`）`python-pptx` 绘图与制图微件库（四角括号、十字准星、极简条码、刻度尺、双环印章、胶囊、圆点评分）
- [build_final_deck.py](./scripts/build_final_deck.py)：指向 `../assets/` 的独立可运行 11 页标杆构建脚本
- [prep_editorial_motifs.py](./scripts/prep_editorial_motifs.py)：`1920×1080` 底纹裁切、黑底线框图亮度转透明通道（`RGBA`）、3D 雕塑边缘羽化脚本
- [make_motion_chart.py](./scripts/make_motion_chart.py)：300 DPI `Noto Sans SC` 暗底跟手速度曲线生成脚本
- [export_pptx_png.py](./scripts/export_pptx_png.py)：Windows PowerPoint COM 无窗口批量导出脚本（带 `ReadOnly=True` 与忙重试）
- [gen_motifs_template.py](./scripts/gen_motifs_template.py)：安全生图模板（从环境变量或外部配置文件读取 Key，**严禁硬编码 Key**）

## 标准执行步骤

### Step 1：对齐官网事实与「大白话」提纲
1. 先核验目标规范官网核心数字与差异点（见 [03_三端规范速查与核验清单.md](./references/03_三端规范速查与核验清单.md)），**不抄官网目录**，每套只留 5~6 条真用得上的规矩。
2. 遵循「**先讲人话、数字退到角标**」原则（见 [02_11页结构蓝图与大白话文案规范.md](./references/02_11页结构蓝图与大白话文案规范.md)），先把核心世界观和对比结论写进伴生 `.md` 速查文档。
3. 严守**配图特征匹配纪律**：只在画面一眼就能说明对应规范特点时才放截图；若开源截图只是无关猫图/贴纸聊天/组件列表，宁可改用清晰的 3D 概念图或原生矢量示意图，绝不硬塞错位截图。

### Step 2：准备氛围底纹、透明线框与数据图
1. 若需为新主题重制背景与 3D 图，使用 [gen_motifs_template.py](./scripts/gen_motifs_template.py)（参考 [04_生图提示词与GitHub排版参考.md](./references/04_生图提示词与GitHub排版参考.md)），要求**中心 75% 纯净留白、严格无文字、无水印、无物体遮挡**。
2. 运行 [prep_editorial_motifs.py](./scripts/prep_editorial_motifs.py) 完成 3 件事：底纹等比裁至 `1920×1080`、黑底线框球体转真透明 `RGBA`、3D 渲染图边缘羽化去方框。
3. 需要物理动效或对比曲线时，运行 [make_motion_chart.py](./scripts/make_motion_chart.py) 生成 300 DPI 同背景色图表，确保图例字号足够大。

### Step 3：用零阴影瑞士制图组件构建 PPTX
1. 直接基于 [pptx_editorial_kit.py](./scripts/pptx_editorial_kit.py) 与 [build_final_deck.py](./scripts/build_final_deck.py) 编写/修改页面。
2. **强制清阴影**：所有图形必须调用 `kill_shadow(sh)`——同时清空 `spPr/a:effectLst` **并把 `p:style/a:effectRef` 设为 `idx="0"`**，否则 PowerPoint 会给每根细分割线、胶囊和卡片挂上灰糊投影。
3. **字体与字号底线**：中文统一 `Noto Sans SC`，数字/URL/仓库名用 `Consolas`；正文 `≥10.7pt`、胶囊 `≥8.6pt`、对比表正文 `≥9.4pt`、标题 `27–39pt`。
4. **节制叠入制图微件**：只在边缘与空隙使用 `✦` 微标、四角括号、`FIG.xx` 编号、极简条码、设计刻度尺（`0–48` / 断点尺）和双环圆形编辑印章，**禁止压住标题或页码的大号水印**。
5. **压轴顺序固定**：P09 三方对比擂台 → P10 昼夜 50/50 结论海报 → P11 开源高星作业地图放最后。

### Step 4：PowerPoint 真实导出与逐页视觉验收（强制）
1. 运行导出脚本（Windows 下 PowerPoint COM 需在沙箱外执行）：
   ```powershell
   python scripts/export_pptx_png.py "输出.pptx" "导出图片" 1,2,3,4,5,6,7,8,9,10,11
   ```
2. **逐页目检全部 11 张 `1920×1080` PNG**，重点排查：
   - 细线、胶囊、卡片下是否完全无默认灰投影；
   - 是否存在孤字换行、行首逗号/句号、英文断词（如 `ARCHIV / E`）；
   - 图层遮挡顺序（例如暗底 `FIG.03` 标签与四角括号是否浮在黑底渲染图**上方**）；
   - 3D 雕塑边缘是否自然融入光晕底纹，有无白/黑矩形接缝；
   - 顶部角标、印章、线框球体、页码与主标题之间留白是否舒适。
3. 有任何微瑕，只改对应页码重导出复检；定稿后清理旧草稿与冗余导出目录，确保交付文件夹清爽。
