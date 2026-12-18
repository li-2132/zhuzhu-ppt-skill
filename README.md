# zhuzhu-ppt-skill

面向计算机和科研组会的 PPT 制作 Skill，覆盖论文精读、文献调研、开题和阶段进展。适用于 Claude Code、Codex、Antigravity 等支持 `SKILL.md` 的 AI Agent。

本项目在原有白底学术风格、论文裁图工具和渲染自检框架的基础上，按一次完整的论文精读汇报的返工经历重写了流程和规范：那份 PPT 前后改了 6 版，讲者提出过约 55 条修改意见。

目标：**讲者拿到就能讲，听众听得懂，不需要逐页过稿。**
当前：使用Skill生成的PPT，仍然需要进行微调，但相比于直接AI生成，整体AI式表达减少很多；口播语言仍有待修改（暂未专门优化）

## v2 主要升级

| 方面 | v1 | v2 |
|---|---|---|
| 叙事 | 按文献调研模板，“结论先行” | 按汇报类型选结构。论文精读按“背景 → 问题 → 方案 → 实验 → 自己的思考 → 备用页”展开，开头不放结论 |
| 论文理解 | 深读机制 | 另外要求写讲解稿：交叉核对数字、联网核实论文对外部系统的说法、对照基线和本文设计、写讲者入门问答 |
| 字号 | 正文 11.5–13pt，图注 9pt | 正文 ≥16pt，标签 ≥14pt，没有灰色小字 |
| 标题 | 一句话结论标题，最长约 34 字 | 8–14 个汉字的书面短标题，不用“X：Y”两段式，不加编号前缀 |
| 页眉页脚 | 左上章节标签，左下汇报标题 | 只保留页码 |
| 页面文字 | 禁用词表 | 再加上：不用“A = B”式表述、不用问句、不写预告语、未解释的缩写不上页面、问题页不出现系统名、问题页结尾写结论句 |
| 示意图 | 生图模型或原生方框 | 优先用论文原图和实物照片，原生图要求结构本身带信息（按比例矩阵、格子、硬件结构示意），不用通用方框图 |
| 讲稿 | 每页 100–250 字口播提纲 | 口播加备查（出处、推导、问答、数据疑点），导出讲稿并估算时长 |
| 自检 | 溢出、OOXML、用词、卡片风 | 新增检查：字号、标题、页眉页脚、缺备注、句式、单位、留白、问题页出现系统名、文字重叠、出界、跨分栏、孤字、回指核对；另有一份讲者视角的逐页清单，以及由子代理扮演听众的走读 |
| 用户介入 | 中途多次确认 | 开头一次问完（可跳过），最多确认一次大纲 |

## 目录结构

```text
zhuzhu-ppt-skill/
├── SKILL.md                              # 入口：原则与 0–8 步工作流
├── references/
│   ├── narrative-guide.md                # 叙事结构、论文精读标准页序、讲解稿、解释深度、大纲自检、结论句
│   ├── de-ai-style-guide.md              # 标题规则、页面句式禁忌、黑名单、数字与单位
│   ├── design-system.md                  # 网格、字号、配色、图示原则、论文图处理、常用版式
│   ├── speaker-notes.md                  # 口播与备查写法
│   └── self-review-checklist.md          # 交付前逐页 / 整套检查清单
└── scripts/
    ├── crop_pdf_figure.py                # PDF 整页预览、300 DPI 裁图、图内区域涂白、坐标网格
    ├── pptx_helpers.py                   # python-pptx 绘制库（标题页码、结论句、格子、标注、图例、表格、备注时长同步、讲稿导出）
    ├── example_build.py                  # 6 页示范稿（以 vLLM 论文为例），可作为构建脚本模板
    └── verify_pptx.py                    # 渲染预览 + 自动检查（含版面检查，--only 可单页检查）
```

## 安装

```bash
# Antigravity（用户级）
git clone https://github.com/li-2132/zhuzhu-ppt-skill.git ~/.gemini/config/skills/zhuzhu-ppt-skill

# Claude Code（用户级）
git clone https://github.com/li-2132/zhuzhu-ppt-skill.git ~/.claude/skills/zhuzhu-ppt-skill

# 或者装到项目里
git clone https://github.com/li-2132/zhuzhu-ppt-skill.git .claude/skills/zhuzhu-ppt-skill
```

其他 Agent 放到各自的 skills 目录即可。

### 依赖

```bash
pip install python-pptx pymupdf pillow playwright
playwright install chromium
# Linux 上无头 Chromium 还需要系统库和中文字体（需要 sudo）：
playwright install-deps chromium
sudo apt-get install -y fonts-noto-cjk   # 或 fonts-wqy-zenhei
```

注意：
- 预览用的是替代字体，粗体和字形可能和 PowerPoint 里不同，最终以 PowerPoint 或 WPS 为准。
- 生成的 `.pptx` 默认使用微软雅黑。

## 使用

在 Agent 里直接说：

> 用 zhuzhu-ppt-skill 帮我把当前目录这篇论文做成组会汇报 PPT，听众主要是做系统的同学，20 页左右。

Agent 会在开头一次问清这些信息：汇报类型、听众、时长或页数、你对论文的熟悉程度、要不要先看大纲。不想回答就说“直接做”，它会用默认值。

交付内容都放在当前目录，`<短名>` 是论文的系统名或简短主题：
- `<短名>_组会汇报_v1.pptx`，每页都有演讲者备注；
- `<短名>_组会汇报_v1_预览/`，预览图按“页码 + 标题”命名；
- `<短名>_组会汇报_v1_讲稿.md`，附预计时长；
- `<短名>_材料/`：讲解稿 `explainer.md`、大纲 `outline.md`、构建脚本、`交付说明.md`（采用的默认值，需要你核对的推断、读图估计的数值和数据疑点）。

单独检查已有的 PPT：

```bash
python3 scripts/verify_pptx.py deck.pptx ./deck_预览 --system <系统名>,<组件名> --problem-pages 3-11
# 只看第 7 张
python3 scripts/verify_pptx.py deck.pptx ./deck_预览 --only 7
```

## 效果展示

以 AGY 为例：

<img width="2542" height="660" alt="image" src="https://github.com/user-attachments/assets/36849268-b4cf-40ad-b142-d4c0b333c117" />

<img width="1920" height="1131" alt="image" src="https://github.com/user-attachments/assets/c8d177c8-aec4-49a9-bc1a-638e737a3a48" />

<img width="1920" height="1118" alt="image" src="https://github.com/user-attachments/assets/7ee29a58-790a-430e-a6c8-bb6a1701680b" />

## 致谢与许可

- 感谢 [LINUX DO](https://linux.do/) 社区的交流与支持。
- 依赖：[python-pptx](https://python-pptx.readthedocs.io/)、[PyMuPDF](https://pymupdf.readthedocs.io/)、[Playwright](https://playwright.dev/)。

MIT License，见 [LICENSE](./LICENSE)。
