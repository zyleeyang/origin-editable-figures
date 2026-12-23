# 复用、修改和重排

使用本机含 lxml 的 Python。以下命令从本技能 scripts 目录运行。输出写新文件。保留用户最近手工改过的 PPTX，使用它的副本做局部更新。

## 读取已有布局

```powershell
python -B revise_pptx.py capture --source current.pptx --slide 1 --output layout.json
python -B revise_pptx.py capture --source current.pptx --compiled confirmed.json --style-profile style.json --output shared.json
```

第一条提取画布、面板对象、文本、分组、明确写出的字号、字形与几何。正文参考字号来自有显式字号的最常见字体组合，面板编号取括号字母的字号。使用前辨认密集格内数字、主题继承及特例。第二条结合原生实测生成的清单，把最新 PPT 的图框换算成绘图区，并带入 Origin 的分组配色。需要精确绘图区时确保参考清单中的源图页、绘图区和现在嵌入对象一致。

新图用 `compile_layout.py plan.json --layout-from shared.json --output compiled.json` 补齐画布、同名面板绘图区和样式。面板改名时用 `layout_id` 指向旧面板。也可仅用 `--style-profile style.json`。清单里相同参数名分别是 `layout_from`、`style_profile`，文件路径相对清单。新图文字中的 `color_group` 对应 `groups.colors`，`role: "panel_letter"` 取题号字号。新图仍按新数据生成轴、刻度、文字和数值。

## 保留手工改动

```powershell
python -B revise_pptx.py replace --source current.pptx --donor native.pptx --panel b --output revised.pptx
python -B revise_pptx.py reflow --source current.pptx --grid 2 3 --order a b c d e f --resize --output rearranged.pptx
```

- 替换用原生复制粘贴生成的供体文件。按 `panel:b:graph` 或 `native:b` 识别，也可传唯一对象名。多次给 `--panel` 可分批替换，`--panel b=A` 把供体 A 放到目标 b。跨页分别给 `--slide` 和 `--donor-slide`，从 1 开始。确保供体的绘图区、刻度、内容与目标手工标注相合。脚本核对宽高比、独占部件、原生内容与预览流，替换嵌入和显示图。图片类型变化时更新对应关系和内容类型。复读所有包部件并记录差异。共享资源、多个预览或旋转对象需单独处理。
- 重排在指定页移动已有顶层面板组。每个面板须有独立组。默认按对象出现顺序，推荐显式给出 `--order`。只移动时保留尺寸。需要缩放时给 `--resize`，按原比例调整组框、显式字号和文本边距。用 `--margins 左 上 右 下`、`--gaps 横 纵` 以 pt 控制空隙。未选对象保持在原位，脚本尝试避让。查看 revision.json 中共享对象重叠、未显式指定字号的文字及缩放比例。统一期刊字号或点线时优先从原生清单计算最终尺寸。
- 保存后在 PowerPoint 中检查变动页面。结构核验、双击激活和修改回写分开记录。

## 新建时的排版与点线

- `--grid 2x3` 或顶层 `"grid":{"rows":2,"columns":3,"margins_pt":[36,36,36,36],"gaps_pt":[24,24]}` 按行排放新图。考虑源图全页边距，保持绘图区等比并重算锚点。此选项替代逐图位置。保留手工布局时省略它。
- 普通文字框默认固定。可移动的注释设置 `"auto_place":true,"max_shift_pt":18`。占用区用顶层 `reserved_regions_pt` 数组给出多个 [左,上,宽,高]。检查 `auto_shifts`、`overlap_candidates` 与 warnings。脚本看旋转后的文字外接框和相邻绘图区，不能代替实际字形、图内数据点与引线的目视判断。刻度和标号有准确位置时勿自动移动。某轴有意留空时在该轴写 `"ticks_intentionally_blank":true`。
- 科研标签可在单个文本项中用 `runs` 代替 text。保留原有定位和尺寸。例 `"runs":[{"text":"α","italic":true},{"text":"  H"},{"text":"2","script":"sub"},{"text":"O  [M+H]"},{"text":"+","script":"super"}]`。支持每段的 bold、italic、font_pt、font_family、color。使用 lxml 写原生上下标，生成后可逐字符编辑。
- `style_final_pt` 写入所需的最终点径、线宽、轴宽、刻度长度等。多个同类对象时通过 `"style_targets":{"marker_diameter":[1,3],"curve_width":[2]}` 明确指定从 1 开始的曲线编号。数据编码的量写入 `data_driven` 列表，或按情况设置 `size_encodes_data`、`width_encodes_data`，不对它们请求固定值。
- 需要补偿时执行 `python -B apply_styles.py compiled.json --output-dir styled`。此步骤限独立单层图及已确认属性。自动另存并重开 OPJU，重新测量后输出 `styled/styled.json`。后面的文字层和原生粘贴均读取该文件。若改动导致几何变化，按新副本重新编译。未要求修改点线时直接用原编译结果。
