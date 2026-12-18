# 多端设计规范对比 · 三端对比 Skill

把 iOS HIG、Android Material 3、HarmonyOS 三套厚重规范，拆成**大白话 + 精密制图感 + 可无损编辑 PPTX + 配套速查 MD**的完整交付包。

- **Skill 工作流**：[SKILL.md](./SKILL.md)
- **11 页可编辑成稿**：[examples/三端设计规范对比.pptx](./examples/三端设计规范对比.pptx)
- **大白话速查表**：[examples/三端设计规范对比速查.md](./examples/三端设计规范对比速查.md)

![P01 封面预览](https://cdn.jsdelivr.net/gh/yangfanwudi/multi-platform-spec-deck@cbd8e5891acea9bc196dff5920071f61acc308b5/previews/01.png)
![P09 三方对比擂台](https://cdn.jsdelivr.net/gh/yangfanwudi/multi-platform-spec-deck@cbd8e5891acea9bc196dff5920071f61acc308b5/previews/09.png)
![P11 开源高星作业地图](https://cdn.jsdelivr.net/gh/yangfanwudi/multi-platform-spec-deck@cbd8e5891acea9bc196dff5920071f61acc308b5/previews/11.png)

## 目录结构

```text
.
├── SKILL.md                    # 完整执行步骤与硬规矩
├── references/                 # 4 份可查阅规范
│   ├── 01_排版视觉令牌与防AI坑指南.md
│   ├── 02_11页结构蓝图与大白话文案规范.md
│   ├── 03_三端规范速查与核验清单.md
│   └── 04_生图提示词与GitHub排版参考.md
├── scripts/                    # 可复用构建与验收脚本
│   ├── pptx_editorial_kit.py   # 零阴影 python-pptx 制图微件库
│   ├── build_final_deck.py     # 11 页标杆构建脚本
│   ├── prep_editorial_motifs.py
│   ├── make_motion_chart.py
│   ├── export_pptx_png.py      # Windows PowerPoint COM 导出
│   └── gen_motifs_template.py  # 安全生图模板（Key 只走环境变量）
├── examples/                   # 标杆 PPTX 与速查 MD
├── previews/                   # 11 张 1920×1080 验收 PNG
└── assets/                     # 底纹、3D 羽化图、图表与线框素材
```

## 使用方式

1. 作为 Agent Skill 使用：把本目录复制到 skills 目录并命名为 `multi-platform-spec-deck`（保留根 `SKILL.md`）。
2. 直接读成稿：先看 `examples/三端设计规范对比.pptx` 和 `examples/三端设计规范对比速查.md`。
3. 运行脚本：需要 Python 3、`python-pptx`、`Pillow`、`numpy`，中文使用 `Noto Sans SC`；`export_pptx_png.py` 依赖 Windows 上的 Microsoft PowerPoint。
4. `gen_motifs_template.py` 需要的生图 Key 只从环境变量 `IMAGE_API_KEY` 或本地外部配置读取，**不要写进仓库**。

## 声明

- 代码与文档基于 MIT License 开源。
- 页面中涉及的 iOS / Android / HarmonyOS 名称、规范与截图版权归各自权利人所有，仅作学习、研究与设计参考；实机截图请遵守对应平台的使用条款。
