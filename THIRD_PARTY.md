# Third-party notices

`dsh-academic-ppt-ops` is MIT-licensed (see `LICENSE`). It ships **no** third-party
template, theme master, image or bundled binary asset.

## Design reference — not included

The layout guidance in `skills/academic-ppt-ops/references/design_rules.md`
(header bar vs. short title anchor, square bullets, restrained low-saturation
palette, six-step type scale) was distilled from the visual treatment of a
publicly released Tsinghua-themed PowerPoint template that is distributed under
**CC BY-NC-SA 4.0** (Attribution–NonCommercial–ShareAlike).

Because that licence forbids commercial use and requires ShareAlike — which is
incompatible with redistributing the assets inside an MIT package — **none of
that template's files are bundled here**: no `.pptx`, no rendered preview
images, no theme master, no licence file from that project.

What the bundle keeps is only the *transferable typographic rules*, restated in
our own words in `design_rules.md`, plus a colour-only theme
(`skills/academic-ppt-ops/themes/thu_violet.json`) whose values are plain
palette, type-scale and decoration flags — no template content is embedded in
it.

If you want the original template, obtain it yourself from its own project page
and comply with its licence (in particular: non-commercial use and
ShareAlike). Do not assume this package grants you any rights to it.

## Trademarks

- "PowerPoint", "Microsoft" and "Windows" are trademarks of Microsoft
  Corporation. This package interacts with a locally installed PowerPoint via
  COM automation on Windows; it is not affiliated with, endorsed by, or
  sponsored by Microsoft.
- DeepSeek, DeepSeek Harness (DSH) and Cordis are marks of their respective
  owners. This is a community plugin, **not** an official DeepSeek product.
- "Tsinghua" and the Tsinghua name/visual identity belong to Tsinghua
  University. The theme name `thu_violet` refers only to a colour palette; this
  package is not affiliated with or endorsed by the university, and includes no
  university logo, master or template.

## Fonts

The skill only writes font *names* into the generated deck (e.g. Microsoft
YaHei, Arial, Source Han Sans). It does not embed or redistribute any font file.
Make sure you have the right to use and distribute whichever fonts you select.

---

## 中文说明

本包为 MIT 许可（见 `LICENSE`），**不附带**任何第三方模板、主题母版、图片或二进制素材。

`references/design_rules.md` 中的版式思路（页眉色带 vs. 标题竖条锚点、方形 bullet、低饱和
主色、六级字号）来自一份公开发布的清华主题 PPT 模板的视觉处理，该模板以
**CC BY-NC-SA 4.0**（署名—非商业性使用—相同方式共享）发布。由于其许可禁止商业使用且要求
相同方式共享，与 MIT 包再分发不兼容，**该模板的任何文件都未打包进本包**——不含其 pptx、
渲染预览图、母版或原始许可文件。

本包保留的只是可迁移的排版规则（已用自己的话重述）与一个纯配色主题
`themes/thu_violet.json`（仅色值、字号档位与装饰开关，不内嵌任何模板内容）。

如需该模板，请自行从原项目页面获取并遵守其许可（尤其是非商业使用与相同方式共享）；不要在
本包中寻找它，也不要认为本包授予了你对该模板的任何权利。

商标：PowerPoint / Microsoft / Windows 为微软商标（本包通过 COM 调用本机已安装的
PowerPoint，与微软无隶属或背书关系）；DeepSeek / DeepSeek Harness / Cordis 为各自权利人
的商标，本包是社区插件，非官方产品；清华名称与视觉识别归清华大学所有，`thu_violet` 仅指一套
配色，本包与该校无隶属关系，不含其校徽、母版或模板。字体只以名称写入生成的 deck，不内嵌、
不再分发任何字体文件。