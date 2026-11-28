# dsh-academic-ppt-ops

学术汇报 PPT 生产线，打包成 DeepSeek Harness 的 bundle。它把一份 Markdown 大纲变成**原生可编辑**的 PowerPoint：真文本框、真表格、真原生图表、真 OMML 公式，而不是一堆贴上去的截图。

装好 bundle 就会注册 `academic-ppt-ops` 这个 skill；只要你说"组会 / 答辩 / 会议报告 / 做 PPT / 改 PPT / 套模板"，agent 会自动读它。

## 它管什么

- **31 种学术页型**，分五组（骨架 / 内容 / 强调 / 分析 / 学术），每种都有字段契约——一页在 outline 里描述，而不是手动画。
- **三层 QA 闸门**：内容层（占位与字段完整性）、布局守卫 `R01-R16`（正文 ≥18pt、标题 26pt、溢出估算、包围盒重叠）、渲染目检（导出每页 PNG 看）。任一层不过，就不算做完。
- **公式三级**：Unicode 文本（缺省）、OMML 原生公式（PowerPoint 里双击可改）、MathML → 截图兜底（精确排版时用）。
- **动画**：整册统一淡入，或按条目分步呈现。
- **讲稿导出 DOCX**：outline 的 `notes:` 字段按页变成讲稿，一页一节。
- **数据直读出图**：`chart:` 页指向 `.xlsx`/`.csv`，build 时自动展开成原生图表的类目与系列。
- **模板槽位**：索引你自己那份 `template.pptx`，再按显式 `slide` + `shape_id` 填文字/图片槽位；模板的不可编辑装饰一律不动。
- **四套配色主题**（`academic_blue` / `gray_white` / `blue_gray` / `violet_academic`），每套只是一个 JSON：色板 + 字号档位 + 装饰开关，复制一份就能改成自己的。

## 目录结构

```
skills/academic-ppt-ops/
├── SKILL.md                     agent 读的规程正文
├── references/                  页型契约、QA 规则 R01-R16、设计规则、
│                                图表指南、三套场景骨架
├── scripts/                     24 个脚本：构建器、三层 QA、公式、
│                                动画、图表（原生 + Pillow 降级）、
│                                模板索引/填充、讲稿导出、数据直读、
│                                并行拆页/合页、COM 导出辅助
├── themes/                      四套配色/字号 JSON
├── profiles/                    一份偏好档案模板
└── examples/                    一份公式语法示例
```

## 安装

**装 bundle（推荐）**——在 Plugins → Add plugin 里装 npm 上的 `dsh-academic-ppt-ops`，或等市场收录后从市场装。bundle 会替你注册 skill。

**只当普通 skill 用**——把目录复制进 skills 根即可，不需要 bundle：

```bash
cp -r skills/academic-ppt-ops ~/.dsh/skills/
```

两种方式 agent 都会发现 `SKILL.md` 并按需加载。

## 怎么用

1. 说清场景，skill 会读你的偏好档案（没有就口头问一次），先写一份 `outline.md` 给你确认，确认后才生成。
2. **组会**——正文 12 页 + 备份 3 页，末页是下一步计划，不是"谢谢"页。
3. **学位答辩**——25-40 页五段式，必须有限制（limitation）与致谢页。
4. **学术会议报告**——15-20 页，不要目录页，第 2 页必须是 30 秒能讲完的引子。

然后构建并过闸：

```bash
cd skills/academic-ppt-ops
python scripts/build_deck.py outline.md -o out/deck.pptx
python scripts/qa_content.py out/deck.pptx --build-log out/deck.build_log.json --outline outline.md
python scripts/qa_layout.py  out/deck.pptx --build-log out/deck.build_log.json --outline outline.md
python scripts/qa_visual.py  out/deck.pptx --out-dir out/render
```

依赖：Python 3.10+，`python-pptx`、`Pillow`、`lxml`（按 python-pptx 1.0.2 测试）；`python-docx` 只用于讲稿导出，`pandas` 只用于读 xlsx/csv 数据文件。不需要联网，不需要 `matplotlib`，不需要 `jinja2`。

### 先跑一遍（不用先写大纲）

包里带了两份**纯合成**示例大纲，数字与结论都是虚构的，只演示页型与字段：

```bash
cd skills/academic-ppt-ops
python scripts/build_deck.py examples/outline_demo.md -o out/demo.pptx   # 13 页，含原生可编辑图表
python scripts/qa_content.py out/demo.pptx
python scripts/qa_layout.py  out/demo.pptx
```

`examples/outline_demo.md` 覆盖 cover / overview / section / background / method /
framework / result_chart / table_page / statement / blockers / plan / backup，
不需要任何外部图片或数据文件。改法见 `examples/README.md`。

三套 QA 的通过线是 `0 error`；warn 要逐条看过。framework 这类流程图页会稳定命中
R09（元素数 >6）——那是启发式计数，四步流程图 = 8 个文本框 + 脚注，属设计内。

## 如实的限制

- **依赖 Python 生态。** 构建走 python-pptx，装不上它就什么都跑不了；这不是纯提示词配方。
- **渲染目检需要 Windows + 本机 PowerPoint。** `qa_visual.py` 通过 COM 调 PowerPoint（`.ps1` 辅助脚本）导出每页 PNG。macOS/Linux，或 Windows 但没装 PowerPoint 时这一层跑不了：跳过它，改用布局 QA 的几何数据 + contact sheet 目检，并在交付时说明。
- **不含任何第三方主题素材。** 包里只有配色参数——没有任何第三方模板 pptx、母版或预览图。版式规则归纳自公开发布的学术模板（其中一份为 CC BY-NC-SA 4.0），但**不分发其任何文件**，见 [THIRD_PARTY.md](THIRD_PARTY.md)。
- **QA 闸门管版式，不管内容真假。** 它验文字是否放得下、字号是否达标、元素是否重叠；验不了你的数据与结论对不对。缺字段标「待补」，不许编。
- **不附带示例 outline。** 内容必须来自你自己的材料；skill 明确禁止编造数据、引用与结果。
- **字体只写名字，不内嵌。** 请只用你有权使用和分发的字体。

## 许可

代码与文档为 MIT（见 [LICENSE](LICENSE)）；该许可只覆盖本包自身，不覆盖任何第三方素材，也不覆盖你生成进 deck 的内容。设计参考的署名说明与商标声明见 [THIRD_PARTY.md](THIRD_PARTY.md)——本包是社区插件，不是 DeepSeek 官方产品。